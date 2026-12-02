"""
AROS details collection service.

Per input row (date, asin, assetid):

  1. Search ALP by ASIN, open the app (lands on the highest version),
     go to the Certification Workflow tab (DEX client only).
  2. Descend versions using the SECURITY workflow START date vs the
     input date (+/- DATE_BUFFER_DAYS, full year/month/day compare):
       - start date too new  -> go down a version
       - start date in range -> check this version
       - start date too old  -> stop descending
       - version has NO workflows -> check the Binary Files tab; count
         CONSECUTIVE no-workflow versions and stop after
         NO_WORKFLOW_CAP (reset the counter on any dated version).
  3. For an in-range version, open the SECURITY workflow's "See Details":
       (A) Manual Activities -> Test Group SECURITY_GROUP -> Show Results
           -> match the assetid to its Asset SHA1/SHA256.
       (B) if the assetid is not found in Manual -> Automated Activities
           -> Pillar SECURITY -> Show Results -> match the assetid.
  4. On a match, record Match_Source (Manual Workflow / Automated
     Workflow / Binary Tab) and the workflow Start date, and collect the
     app's General Information.

Reuses the browser / workflow / asset-collection machinery from
FpService; this class only redefines the descent + adds the Automated
SECURITY path and the fast no-workflow handling.
"""

import re
from datetime import datetime, timedelta

from fp.services.fp_service import FpService


# Days of slack around the workflow START date (start-anchored).
DATE_BUFFER_DAYS = 2

# Stop after this many CONSECUTIVE versions that have no workflows.
NO_WORKFLOW_CAP = 3

# Match_Source labels for the output.
SRC_MANUAL = "Manual Workflow"
SRC_AUTOMATED = "Automated Workflow"
SRC_BINARY = "Binary Tab"

# The exact "no workflows" message shown for the selected client.
_NO_WORKFLOWS_RE = re.compile(
    r"no\s+workflows\s+available\s+for\s+the\s+selected\s+client",
    re.IGNORECASE,
)


class AROSService(FpService):

    # ------------------------------------------------------------------
    # Fast Certification-Workflow open: return as soon as EITHER real
    # workflow rows OR the "no workflows" message appears (no long wait).
    # ------------------------------------------------------------------

    def open_cert_workflow_fast(self, app_page, sku, version):
        """
        Navigate to the Certification Workflow tab (DEX) for a
        SKU/version and resolve its state quickly.

        Returns one of:
          "ROWS"        -> real workflow rows rendered
          "NO_WORKFLOWS"-> "no workflows available for the selected client"
          "UNAVAILABLE" -> version unavailable / being processed (modal)
          "TIMEOUT"     -> neither appeared in time
        """
        url = self._cert_workflow_url(sku, version)
        app_page.goto(url, wait_until="domcontentloaded")

        # While loading, ALP briefly shows a "Requested version is
        # unavailable ... being processed. Note: Closing this pop-up will
        # open the detail page" modal + a "Please wait" splash. This is
        # TRANSIENT and OVERLAYS the real page -- the workflow table (or
        # the genuine no-workflows message) renders behind/after it. Per
        # the modal's own note, DISMISSING it reveals the detail page.
        #
        # Bug we are fixing: previously we (a) required a SECURITY row to
        # consider the table "present" and (b) treated the modal as
        # fatal -- so versions that HAD workflows (even 7 of them) were
        # wrongly skipped as "unavailable". Now we wait for the workflow
        # TABLE (any rows) OR the no-workflows message, dismissing the
        # transient modal and re-checking, before ever giving up.
        for _ in range(6):
            self._poll_until(
                app_page,
                lambda: (
                    self._workflow_table_rendered(app_page)
                    or self._no_workflows_showing(app_page)
                ),
                timeout_ms=self.RENDER_TIMEOUT_MS,
            )

            if self._no_workflows_showing(app_page):
                return "NO_WORKFLOWS"
            if self._workflow_table_rendered(app_page):
                return "ROWS"

            # Table not seen yet. If the transient modal is up, dismiss
            # it (that reveals the detail page) and loop to re-check.
            if self._version_unavailable_showing(app_page):
                self._dismiss_blocking_dialog(app_page)
                app_page.wait_for_timeout(700)
                continue

            # Nothing yet -> let it settle briefly and re-check.
            app_page.wait_for_timeout(700)

        # Exhausted retries.
        if self._no_workflows_showing(app_page):
            return "NO_WORKFLOWS"
        if self._workflow_table_rendered(app_page):
            return "ROWS"
        self._diag_workflow_state(app_page)
        if self._version_unavailable_showing(app_page):
            self._dismiss_blocking_dialog(app_page)
            return "UNAVAILABLE"
        return "TIMEOUT"

    def _workflow_table_rendered(self, app_page):
        """
        True when the Workflows table has rendered ANY real row (not the
        'Loading...' placeholder), regardless of pillar. This is the
        open-state signal; whether a SECURITY workflow exists is decided
        later by read_security_workflows(). Also true if the 'Workflows
        (N)' header with N>0 is present.
        """
        try:
            return app_page.evaluate(
                r"""
                () => {
                  // "Workflows (N)" header with N > 0.
                  const hdr = [...document.querySelectorAll('*')]
                    .map(n => (n.childElementCount===0 ? (n.innerText||'') : ''))
                    .find(t => /Workflows\s*\((\d+)\)/.test(t));
                  if (hdr) {
                    const m = hdr.match(/Workflows\s*\((\d+)\)/);
                    if (m && parseInt(m[1],10) > 0) return true;
                  }
                  // Or a real table row with a workflow id + See Details.
                  const trs = [...document.querySelectorAll('table tbody tr')];
                  return trs.some(tr => {
                    const txt = tr.innerText || '';
                    if (/loading/i.test(txt)) return false;
                    return [...tr.querySelectorAll('button,a')]
                        .some(b => /see details/i.test((b.innerText||'')));
                  });
                }
                """
            )
        except Exception:
            return False

    def _diag_workflow_state(self, app_page):
        """Log what's actually on the workflow page (diagnostic)."""
        try:
            info = app_page.evaluate(
                r"""
                () => {
                  const dlg = document.querySelector('[role="dialog"]');
                  const trs = document.querySelectorAll('table tbody tr');
                  const heads = [...document.querySelectorAll('h1,h2,h3')]
                      .map(h => (h.innerText||'').trim()).slice(0,6);
                  return {
                    url: location.href,
                    hasDialog: !!dlg,
                    dialogText: dlg ? (dlg.innerText||'').slice(0,160) : '',
                    tableRowCount: trs.length,
                    headings: heads,
                    bodyHasNoWorkflows:
                      /no workflows/i.test(document.body.innerText||''),
                  };
                }
                """
            )
            self.log(f"      [diag] {info}")
        except Exception as exc:
            self.log(f"      [diag] failed: {exc}")

    def _no_workflows_showing(self, app_page):
        """True if the 'no workflows available for the selected client'
        message is on screen."""
        try:
            return app_page.evaluate(
                r"""
                () => /no\s+workflows\s+available\s+for\s+the\s+selected\s+client/i
                    .test(document.body.innerText || '')
                """
            )
        except Exception:
            return False

    # ------------------------------------------------------------------
    # Workflow rows WITH the START date (start-anchored, full date).
    # ------------------------------------------------------------------

    def read_security_workflows(self, app_page):
        """
        Return SECURITY workflow rows (pillar contains SECURITY) as:
            {index, wf_id, start_date (datetime|None)}
        The date is taken from the START TIME column (index 2).
        """
        rows = app_page.evaluate(
            """
            () => {
              const trs = [...document.querySelectorAll('table tbody tr')];
              return trs.map((r, i) => {
                const cells = [...r.querySelectorAll('td')]
                    .map(c => c.innerText.trim());
                return { index: i, cells };
              });
            }
            """
        )
        out = []
        for r in rows or []:
            cells = r.get("cells") or []
            wf_id = cells[0] if len(cells) > 0 else ""
            pillar = cells[1] if len(cells) > 1 else ""
            start_text = cells[2] if len(cells) > 2 else ""
            if wf_id and "SECURITY" in pillar.upper():
                out.append({
                    "index": r["index"],
                    "wf_id": wf_id,
                    "start_date": self._parse_workflow_date(start_text),
                })
        return out

    # ------------------------------------------------------------------
    # Automated Activities -> SECURITY pillar -> Show Results
    # ------------------------------------------------------------------

    def _automated_security_present(self, app_page):
        """Single check: is there an Automated Activities row whose Pillar
        is exactly SECURITY with a Show Results action?"""
        try:
            return app_page.evaluate(
                r"""
                () => {
                  const trs = [...document.querySelectorAll('table tbody tr')];
                  return trs.some(tr => {
                    const cells = [...tr.querySelectorAll('td')]
                        .map(c => c.innerText.trim());
                    const isSec = cells.some(c => /^SECURITY$/i.test(c));
                    const hasBtn = [...tr.querySelectorAll('button,a')]
                        .some(b => /show results/i.test((b.innerText||'')));
                    return isSec && hasBtn;
                  });
                }
                """
            )
        except Exception:
            return False

    def has_automated_security(self, app_page):
        """
        True if the Automated Activities table has a SECURITY-pillar row
        with a Show Results action. Polls briefly because the Automated
        table can render a moment after See Details opens (a single
        immediate check was missing it -> falsely reporting 'no
        Automated SECURITY').
        """
        self._poll_until(
            app_page,
            lambda: self._automated_security_present(app_page),
            timeout_ms=5000,
        )
        return self._automated_security_present(app_page)

    def click_automated_security_show_results(self, app_page):
        """
        Click 'Show Results' on the Automated Activities row whose Pillar
        is exactly SECURITY. Returns True if the SECURITY Automation
        Activity page rendered (same asset layout as the manual one).
        """
        clicked = app_page.evaluate(
            r"""
            () => {
              const trs = [...document.querySelectorAll('table tbody tr')];
              const row = trs.find(tr => {
                const cells = [...tr.querySelectorAll('td')]
                    .map(c => c.innerText.trim());
                return cells.some(c => /^SECURITY$/i.test(c))
                    && [...tr.querySelectorAll('button,a')]
                        .some(b => /show results/i.test((b.innerText||'')));
              });
              if (!row) return false;
              const btn = [...row.querySelectorAll('button,a')]
                  .find(b => /show results/i.test((b.innerText||'')));
              if (!btn) return false;
              btn.click();
              return true;
            }
            """
        )
        if not clicked:
            return False
        # The automation activity page shows the same Asset ID / SHA1 /
        # SHA256 fields (+ binary dropdown) as the manual one.
        return self._poll_until(
            app_page,
            lambda: self._asset_fields_ready(app_page),
        )

    def _asset_fields_ready(self, app_page):
        """True once an Asset ID value (digits) or the asset-id dropdown
        has rendered on a Show-Results page (manual or automated)."""
        try:
            return app_page.evaluate(
                r"""
                () => {
                  const idLabel = [...document.querySelectorAll('*')].find(
                    n => n.children.length === 0 && n.innerText
                         && n.innerText.trim() === 'Asset ID');
                  if (idLabel && idLabel.parentElement) {
                    const v = idLabel.parentElement.innerText
                        .replace('Asset ID','').trim();
                    if (/\d{3,}/.test(v)) return true;
                  }
                  const trigs = [...document.querySelectorAll(
                    'button[aria-haspopup="listbox"]')];
                  return trigs.some(t => /^\d+$/.test(
                    (t.innerText||'').trim().split('\n')[0].trim()));
                }
                """
            )
        except Exception:
            return False

    # ------------------------------------------------------------------
    # Per-version: try Manual SECURITY_GROUP, then Automated SECURITY.
    # Returns (sha1, sha256, source) on a match, else (None, None, None).
    # ------------------------------------------------------------------

    def _match_in_workflow(self, app_page, sku, version, target, wf):
        """
        For one SECURITY workflow (row `wf`), open See Details and look
        for `target` assetid in Manual SECURITY_GROUP first, then in
        Automated SECURITY. Returns (sha1, sha256, source) or Nones.
        """
        # Manual path.
        if not self.open_cert_workflow(app_page, sku, version):
            return None, None, None
        if not self.click_see_details(app_page, wf["index"]):
            self.log(f"      wf {wf['wf_id'][:8]}: See Details failed.")
            return None, None, None

        if self.has_manual_security_group(app_page):
            if self.click_security_group_show_results(app_page):
                found = self.collect_asset_sha1_map(app_page, {target})
                pair = found.get(target)
                if pair and pair[0]:
                    self.log(f"      >>> matched in MANUAL "
                             f"(v{version})")
                    return pair[0], pair[1], SRC_MANUAL
                self.log(f"      wf {wf['wf_id'][:8]}: asset not in "
                         f"Manual SECURITY_GROUP.")
        else:
            self.log(f"      wf {wf['wf_id'][:8]}: no Manual SECURITY_GROUP.")

        # Automated path (re-open See Details fresh: SPA back is flaky).
        if not self.open_cert_workflow(app_page, sku, version):
            return None, None, None
        if not self.click_see_details(app_page, wf["index"]):
            return None, None, None
        if self.has_automated_security(app_page):
            if self.click_automated_security_show_results(app_page):
                found = self.collect_asset_sha1_map(app_page, {target})
                pair = found.get(target)
                if pair and pair[0]:
                    self.log(f"      >>> matched in AUTOMATED "
                             f"(v{version})")
                    return pair[0], pair[1], SRC_AUTOMATED
                self.log(f"      wf {wf['wf_id'][:8]}: asset not in "
                         f"Automated SECURITY.")
        else:
            self.log(f"      wf {wf['wf_id'][:8]}: no Automated SECURITY.")

        return None, None, None

    # ------------------------------------------------------------------
    # Main: descend versions bounded by the workflow start date window.
    # Returns dict on match, else None.
    # ------------------------------------------------------------------

    def find_asset(self, app_page, sku, assetid, input_date):
        """
        Descend the app's non-beta versions (newest first) using the
        SECURITY workflow START date vs `input_date` (+/-DATE_BUFFER_DAYS).

        Returns on match:
            {version, sha1, sha256, source, workflow_start_date}
        else None.
        """
        target = str(assetid).strip()
        lo = input_date - timedelta(days=DATE_BUFFER_DAYS)
        hi = input_date + timedelta(days=DATE_BUFFER_DAYS)
        self.log(f"  window: {lo.date()} .. {hi.date()} (start-anchored)")

        versions = self._read_all_versions(app_page, sku)
        versions = sorted(set(versions), reverse=True)  # newest first
        self.log(f"  versions (newest first): {versions}")

        consecutive_no_wf = 0

        for version in versions:
            state = self.open_cert_workflow_fast(app_page, sku, version)

            # --- version has no workflows -> binary tab fallback ---
            if state == "NO_WORKFLOWS":
                consecutive_no_wf += 1
                self.log(f"  v{version}: no workflows "
                         f"(consecutive={consecutive_no_wf}); "
                         f"checking Binary Tab.")
                res = self._try_binary_tab(app_page, sku, version, target)
                if res:
                    return res
                if consecutive_no_wf >= NO_WORKFLOW_CAP:
                    self.log(f"  reached {NO_WORKFLOW_CAP} consecutive "
                             f"no-workflow versions; stopping.")
                    break
                continue

            if state == "UNAVAILABLE":
                self.log(f"  v{version}: unavailable; skipping.")
                # Not a dated signal; treat like a skip (do not reset).
                continue

            if state != "ROWS":
                self.log(f"  v{version}: workflows did not render; skipping.")
                continue

            # A dated version -> reset the consecutive no-workflow counter.
            consecutive_no_wf = 0

            workflows = self.read_security_workflows(app_page)
            starts = [w["start_date"] for w in workflows if w["start_date"]]
            if starts:
                newest = max(starts)
                oldest = min(starts)
                if newest < lo:
                    self.log(f"  v{version}: SECURITY start "
                             f"{newest.date()} older than window; stopping.")
                    break
                if oldest > hi:
                    self.log(f"  v{version}: SECURITY start "
                             f"{oldest.date()} newer than window; going lower.")
                    continue

            if not workflows:
                self.log(f"  v{version}: workflows present but none are "
                         f"SECURITY; checking Binary Tab.")
                res = self._try_binary_tab(app_page, sku, version, target)
                if res:
                    res["workflow_start_date"] = None
                    return res
                continue

            # At least one SECURITY workflow's start date is in the window
            # (or the workflows had no parseable start date -- check anyway).
            in_range = [
                w for w in workflows
                if w["start_date"] is None or (lo <= w["start_date"] <= hi)
            ]
            self.log(f"  v{version}: {len(in_range)} in-range SECURITY "
                     f"workflow(s); checking for asset {target}.")

            matched_wf_start = None
            for wf in in_range:
                sha1, sha256, src = self._match_in_workflow(
                    app_page, sku, version, target, wf
                )
                if wf["start_date"] is not None:
                    matched_wf_start = wf["start_date"]
                if sha1:
                    return {
                        "version": version,
                        "sha1": sha1,
                        "sha256": sha256,
                        "source": src,
                        "workflow_start_date": wf["start_date"],
                    }

            # Not in Manual or Automated SECURITY for this in-range
            # version -> also check the Binary Files tab (same as a manual
            # reviewer would), before descending further.
            self.log(f"  v{version}: not in workflow; checking Binary Tab.")
            res = self._try_binary_tab(app_page, sku, version, target)
            if res:
                res["workflow_start_date"] = matched_wf_start
                return res

        self.log(f"  assetid {target} not found.")
        return None

    def _try_binary_tab(self, app_page, sku, version, target):
        """Binary Files tab fallback for a no-workflow version. Returns a
        match dict or None."""
        if not self.open_binary_tab(app_page, sku, version):
            self.log(f"    v{version}: binary tab unavailable.")
            return None
        # Fast exit: if the panel explicitly says there is no malware
        # data, there are NO Asset ID / SHA fields to read. Trying to
        # cycle the binary dropdown here just polls (and can hang on an
        # .aab / single-binary page like Tubi), so bail immediately.
        if self._no_malware_results(app_page):
            self.log(f"    v{version}: no malware detection results; "
                     f"nothing to read in binary tab.")
            return None
        found = self.collect_binary_tab_assets(app_page, {target})
        pair = found.get(target)
        if pair and pair[0]:
            self.log(f"    >>> matched in BINARY TAB (v{version})")
            return {
                "version": version,
                "sha1": pair[0],
                "sha256": pair[1],
                "source": SRC_BINARY,
                "workflow_start_date": None,
            }
        seen = ", ".join(sorted(found.keys())) or "none"
        self.log(f"    v{version}: asset not in binary tab (seen: {seen}).")
        return None

    # ------------------------------------------------------------------
    # Per-row orchestration.
    # ------------------------------------------------------------------

    def _sku_from_href(self, href):
        import re as _re
        m = _re.search(r"/sku/([^/]+)/version/\\d+", href or "")
        if not m:
            m = _re.search(r"/sku/([^/?]+)", href or "")
        return m.group(1) if m else None

    def find_app_sku_by_package(self, package):
        """
        Search ALP by the PACKAGE name and return a SKU -- used when the
        row has no ASIN, or the ASIN search found no app.

        Only opens the app when the package search returns EXACTLY ONE
        app. Several results is ambiguous (could be the wrong app), so it
        returns None and the row goes to MANUAL_CHECK.
        """
        package = (package or "").strip()
        if not package:
            return None
        self.page.bring_to_front()
        self.search_package(package)
        apps = self.collect_result_apps()
        titles = ", ".join((a.get("title") or "?") for a in apps[:5])
        self.log(f"  package {package!r}: apps found={len(apps)} [{titles}]")
        if len(apps) != 1:
            if len(apps) > 1:
                self.log("  package search ambiguous (more than one app); "
                         "not opening.")
            return None
        return self._sku_from_href(apps[0].get("href") or "")

    def process_row(self, asin, assetid, input_date, package=""):
        """
        Full flow for one row. Returns (values dict, status string).
        values is keyed by the AROS result columns.
        """
        from aros.excel_aros import RESULT_COLUMNS, MANUAL_CHECK

        def manual(reason):
            v = {c: MANUAL_CHECK for c in RESULT_COLUMNS}
            v["asin"] = asin
            v["assetid"] = assetid
            v["date"] = input_date
            return v, reason

        if asin:
            sku = self.find_app_sku(asin)
        else:
            self.log("  no ASIN on this row; searching by package.")
            sku = None
        if not sku:
            # ASIN returned no / ambiguous app -> fall back to package.
            if package:
                self.log(f"  ASIN gave no app; trying package {package!r}.")
                sku = self.find_app_sku_by_package(package)
            if not sku:
                return manual("NO APP (ASIN + package) -> MANUAL_CHECK")

        match = self.find_asset(self.page, sku, assetid, input_date)
        if not match:
            return manual("NOT FOUND -> MANUAL_CHECK")

        info = self.collect_general_info(self.page, sku, match["version"])
        wsd = match["workflow_start_date"]
        values = {
            "date": input_date,
            "asin": asin,
            "assetid": assetid,
            "App_Title": info.get("App_Title") or MANUAL_CHECK,
            "App_Status": info.get("Version_Status") or "NA",
            "Live_ASIN": info.get("Live_ASIN") or "NA",
            "Test_ASIN": info.get("Test_ASIN") or "NA",
            "Version": match["version"],
            "Workflow_Start_Date": (
                wsd.strftime("%Y-%m-%d") if isinstance(wsd, datetime)
                else "NA"
            ),
            "Match_Source": match["source"],
            "ALP_Link": info.get("ALP_Link") or "",
            "Asset_SHA1": match["sha1"],
            "Asset_SHA256": match["sha256"] or "NA",
        }
        status = (f"MATCH v{match['version']} [{match['source']}] "
                  f"{values['App_Title']}")
        return values, status
