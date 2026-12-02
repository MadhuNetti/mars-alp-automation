"""
False-Positive SHA1 collection service.

Given a WK34 "False Positive" spreadsheet (ASIN + assetid + App-Version
per row), this service, for each app:

    1. Searches ALP by ASIN (a clean 1-to-1 lookup).
    2. Opens the app and navigates to the version named in the Excel
       (the version where malware was flagged).
    3. Opens the Certification Workflow tab and, for each workflow
       (tried nearest-date-first for speed), clicks "See Details" and
       looks at Manual Activities for a SECURITY_GROUP row.
    4. Clicks that row's "Show Results" to reach the Security Manual
       Activity page, then cycles the Asset-ID dropdown and records each
       (Asset ID -> Asset SHA1) pair.
    5. Matches the Excel row's assetid to collect its Asset SHA1.

The heavy browser/session/search machinery is inherited from
AlpService; this class only adds the certification-workflow logic.
"""

import re
from datetime import datetime

from alp.services.alp_service import AlpService


class FpService(AlpService):

    # Heading shown on the drill-down page that holds Asset ID / SHA1.
    SECURITY_ACTIVITY_HEADING = "Security Manual Activity"

    # -----------------------------------------------------------------
    # ASIN search
    # -----------------------------------------------------------------

    def find_app_sku(self, asin):
        """
        Search ALP by ASIN. Return the SKU of the single matching app,
        or None if there are zero or more than one results.
        """
        self.page.bring_to_front()
        self.search_package(asin)  # exact term, inherited

        banner_count = self.get_result_count()
        apps = self.collect_result_apps()
        self.log(f"  ASIN {asin}: apps found={len(apps)} banner={banner_count}")

        # Exactly one app expected for an ASIN.
        if not apps or len(apps) != 1:
            return None

        href = apps[0].get("href") or ""
        m = re.search(r"/sku/([^/]+)/version/\d+", href)
        if not m:
            # Fall back to a looser SKU match.
            m = re.search(r"/sku/([^/?]+)", href)
        return m.group(1) if m else None

    # -----------------------------------------------------------------
    # Certification-workflow navigation
    # -----------------------------------------------------------------

    def _cert_workflow_url(self, sku, version):
        return (
            f"{self.ALP_URL}appDetails/sku/{sku}"
            f"/version/{version}?SelectedTab=certificationWorkflow&client=DEX"
        )

    def open_cert_workflow(self, app_page, sku, version):
        """
        Navigate to the Certification Workflow tab for a SKU/version.
        Returns True if the workflows table rendered, False otherwise
        (e.g. the version is unavailable / being processed).
        """
        url = self._cert_workflow_url(sku, version)
        app_page.goto(url, wait_until="domcontentloaded")

        rendered = self._poll_until(
            app_page,
            lambda: self._workflow_rows_present(app_page),
        )
        if not rendered and self._version_unavailable_showing(app_page):
            self._dismiss_blocking_dialog(app_page)
            return False
        return rendered

    def _workflow_rows_present(self, app_page):
        """
        True only when REAL workflow rows have rendered -- not the
        transient 'Loading workflows...' placeholder row. A real row has
        a 'See Details' button and a pillar cell mentioning SECURITY.
        """
        try:
            return app_page.evaluate(
                """
                () => {
                  const trs = [...document.querySelectorAll('table tbody tr')];
                  return trs.some(tr => {
                    const txt = tr.innerText || '';
                    if (/loading/i.test(txt)) return false;
                    const hasBtn = [...tr.querySelectorAll('button,a')]
                        .some(b => /see details/i.test((b.innerText||'')));
                    const hasSecurity = /SECURITY/i.test(txt);
                    return hasBtn && hasSecurity;
                  });
                }
                """
            )
        except Exception:
            return False

    def read_workflow_rows(self, app_page):
        """
        Return the workflows-list rows as a list of dicts:
            {index, wf_id, date}   (date = parsed datetime or None)

        Uses the End Time cell (index 3) for the date, falling back to
        Start Time (index 2). index is the row's position in the table.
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
            # Expect [ID, Pillar, Start, End, TimeTaken, Status, (btn)].
            wf_id = cells[0] if len(cells) > 0 else ""
            end_text = cells[3] if len(cells) > 3 else ""
            start_text = cells[2] if len(cells) > 2 else ""
            date = self._parse_workflow_date(end_text) or \
                self._parse_workflow_date(start_text)
            # Only keep rows that look like workflow rows (have a uuid-ish
            # id and a pillar mentioning SECURITY).
            pillar = cells[1] if len(cells) > 1 else ""
            if wf_id and "SECURITY" in pillar.upper():
                out.append({
                    "index": r["index"],
                    "wf_id": wf_id,
                    "date": date,
                })
        return out

    @staticmethod
    def _parse_workflow_date(text):
        """
        'Sat, 22 Aug 2026 03:41:34 GMT' -> datetime(2026, 8, 22).
        Returns None if no date found.
        """
        if not text:
            return None
        m = re.search(r"(\d{1,2})\s+([A-Za-z]{3})\s+(\d{4})", text)
        if not m:
            return None
        try:
            return datetime.strptime(
                f"{m.group(1)} {m.group(2)} {m.group(3)}", "%d %b %Y"
            )
        except ValueError:
            return None

    def order_workflows_by_date(self, workflows, excel_date):
        """
        Return workflow rows ordered by closeness to `excel_date`
        (nearest first). Rows with no parseable date go last, in their
        original order. If excel_date is None, keep original order.
        """
        if excel_date is None:
            return list(workflows)

        def key(wf):
            d = wf.get("date")
            if d is None:
                return (1, 0)
            return (0, abs((d - excel_date).days))

        return sorted(workflows, key=key)

    # -----------------------------------------------------------------
    # See Details -> Manual SECURITY_GROUP -> Show Results
    # -----------------------------------------------------------------

    def click_see_details(self, app_page, wf_index):
        """
        Click the 'See Details' button for the workflow at row `wf_index`
        in the workflows table. Returns True if the expanded view
        (Automated / Manual Activities) rendered.
        """
        clicked = app_page.evaluate(
            """
            (idx) => {
              const trs = [...document.querySelectorAll('table tbody tr')];
              const tr = trs[idx];
              if (!tr) return false;
              const btn = [...tr.querySelectorAll('button,a')]
                  .find(b => /see details/i.test((b.innerText||'')));
              if (!btn) return false;
              btn.click();
              return true;
            }
            """,
            wf_index,
        )
        if not clicked:
            return False
        return self._poll_until(
            app_page,
            lambda: self._activities_present(app_page),
        )

    def _activities_present(self, app_page):
        """
        True when the See Details expanded view has finished loading:
        the Manual/Automated Activities headings are present AND the
        tables have real rows (a Test Group / pillar cell), not a
        'Loading...' placeholder.
        """
        try:
            return app_page.evaluate(
                """
                () => {
                  const heads = [...document.querySelectorAll('h1,h2,h3')]
                      .map(h => h.innerText.trim());
                  const hasHead = heads.some(t => /Manual Activities/i.test(t))
                      || heads.some(t => /Automated Activities/i.test(t));
                  if (!hasHead) return false;
                  const trs = [...document.querySelectorAll('table tbody tr')];
                  if (!trs.length) return false;
                  // Any still-loading row -> not ready yet.
                  if (trs.some(tr => /loading/i.test(tr.innerText || '')))
                      return false;
                  // Require at least one row that looks like an activity
                  // (mentions a GROUP or a pillar keyword).
                  return trs.some(tr => {
                    const t = tr.innerText || '';
                    return /_GROUP|SECURITY|POLICY|FUNCTIONAL/i.test(t);
                  });
                }
                """
            )
        except Exception:
            return False

    def _manual_security_group_present(self, app_page):
        """Single check: is there a Test Group cell == SECURITY_GROUP?"""
        try:
            return app_page.evaluate(
                """
                () => {
                  const trs = [...document.querySelectorAll('table tbody tr')];
                  return trs.some(tr => {
                    const cells = [...tr.querySelectorAll('td')]
                        .map(c => c.innerText.trim());
                    return cells.some(c => /^SECURITY_GROUP$/i.test(c));
                  });
                }
                """
            )
        except Exception:
            return False

    def has_manual_security_group(self, app_page):
        """
        True if the expanded view's Manual Activities table has a row
        whose Test Group cell is SECURITY_GROUP. Polls briefly to allow
        the Manual Activities table to finish loading (it can render a
        moment after the Automated table).
        """
        # Poll: the manual table may still be loading when we first look.
        self._poll_until(
            app_page,
            lambda: self._manual_security_group_present(app_page),
            timeout_ms=5000,
        )
        return self._manual_security_group_present(app_page)

    def click_security_group_show_results(self, app_page):
        """
        Click 'Show Results' on the Manual Activities row whose Test
        Group is SECURITY_GROUP. Returns True if the Security Manual
        Activity page rendered.
        """
        clicked = app_page.evaluate(
            """
            () => {
              const trs = [...document.querySelectorAll('table tbody tr')];
              const row = trs.find(tr => {
                const cells = [...tr.querySelectorAll('td')]
                    .map(c => c.innerText.trim());
                return cells.some(c => /^SECURITY_GROUP$/i.test(c));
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
        # Wait for the heading AND the asset fields to actually render
        # (the page shows the heading before the Asset ID/SHA1 load).
        return self._poll_until(
            app_page,
            lambda: self._security_activity_ready(app_page),
        )

    def _on_security_activity(self, app_page):
        try:
            return app_page.evaluate(
                """
                (h) => [...document.querySelectorAll('h1,h2,h3')]
                    .some(el => el.innerText.trim() === h)
                """,
                self.SECURITY_ACTIVITY_HEADING,
            )
        except Exception:
            return False

    def _security_activity_ready(self, app_page):
        """
        True when the Security Manual Activity page has rendered the
        asset details: the heading is present AND either an 'Asset ID'
        value (digits) or the asset-id dropdown has appeared.
        """
        if not self._on_security_activity(app_page):
            return False
        try:
            return app_page.evaluate(
                """
                () => {
                  // Asset ID value present?
                  const idLabel = [...document.querySelectorAll('*')].find(
                    n => n.children.length === 0 && n.innerText
                         && n.innerText.trim() === 'Asset ID');
                  if (idLabel && idLabel.parentElement) {
                    const v = idLabel.parentElement.innerText
                        .replace('Asset ID','').trim();
                    if (/\\d{3,}/.test(v)) return true;
                  }
                  // Or the asset-id dropdown (digits) is present.
                  const trigs = [...document.querySelectorAll(
                    'button[aria-haspopup=\\"listbox\\"]')];
                  return trigs.some(t => /^\\d+$/.test(
                    (t.innerText||'').trim().split('\\n')[0].trim()));
                }
                """
            )
        except Exception:
            return False

    # -----------------------------------------------------------------
    # Security Manual Activity page: asset-id dropdown + SHA1
    # -----------------------------------------------------------------

    # Pillar chip labels that identify the pillar dropdown (to exclude).
    _PILLAR_LABELS = ("DEX", "AQUILA", "PARALLEL BINARY", "RING")

    def _binary_dropdown_trigger(self, app_page):
        """
        Return the Playwright locator for the BINARY dropdown trigger on
        the Security Manual Activity page.

        The page has three listbox triggers: version (e.g.
        '1.0 (0) - REJECTED'), pillar (e.g. 'DEX'), and the binary
        selector (e.g. 'APK1' / '1996296020_cloned_cis'). We identify
        the binary one by elimination: not the version (has '(N)') and
        not a pillar chip.
        """
        triggers = app_page.locator(self.LISTBOX_TRIGGER)
        for i in range(triggers.count()):
            trig = triggers.nth(i)
            try:
                text = (trig.inner_text() or "").strip()
            except Exception:
                text = ""
            first = text.splitlines()[0].strip() if text else ""
            if not first:
                continue
            # Version dropdown: contains a '(<digits>)' version marker.
            if re.search(r"\(\d+\)", first):
                continue
            # Pillar dropdown: one of the known pillar labels.
            if first.upper() in self._PILLAR_LABELS:
                continue
            return trig
        return None

    def _current_asset_fields(self, app_page):
        """
        Read Asset ID, Asset SHA1 and Asset SHA256 for the currently
        shown asset. Returns (asset_id, sha1, sha256), all strings
        (sha1/sha256 lowercased; '' if malformed).
        """
        data = app_page.evaluate(
            """
            () => {
              const val = (label) => {
                const el = [...document.querySelectorAll('*')].find(
                  n => n.children.length === 0 && n.innerText
                       && n.innerText.trim() === label);
                if (!el || !el.parentElement) return '';
                return el.parentElement.innerText
                    .replace(label, '').trim().replace(/\\s+/g, ' ');
              };
              return {
                id: val('Asset ID'),
                sha1: val('Asset SHA1'),
                sha256: val('Asset SHA256'),
              };
            }
            """
        )
        asset_id = (data or {}).get("id", "").strip()
        sha1 = (data or {}).get("sha1", "").strip().lower()
        sha256 = (data or {}).get("sha256", "").strip().lower()
        if not re.fullmatch(r"[a-f0-9]{40}", sha1):
            sha1 = ""
        if not re.fullmatch(r"[a-f0-9]{64}", sha256):
            sha256 = ""
        return asset_id, sha1, sha256

    def collect_asset_sha1_map(self, app_page, targets=None):
        """
        On the Security Manual Activity page, read the asset details for
        each BINARY in the binary dropdown and return
            { asset_id (str) : (sha1, sha256) }.

        The dropdown on this page selects the BINARY (e.g. 'APK1',
        '1996296020_cloned_cis'); each binary reveals its own Asset ID /
        Asset SHA1 / Asset SHA256. We read the landed binary first, then
        cycle the others -- stopping early once every id in `targets`
        has been found.
        """
        result = {}
        targets = {str(t).strip() for t in (targets or []) if str(t).strip()}

        def _record_current():
            aid, s1, s256 = self._current_asset_fields(app_page)
            if aid:
                result[aid] = (s1, s256)
            return aid

        def _targets_found():
            return bool(targets) and targets.issubset(result.keys())

        # Read the landed binary first (poll until the Asset ID renders).
        self._poll_until(
            app_page,
            lambda: self._current_asset_fields(app_page)[0] != "",
            timeout_ms=8000,
        )
        _record_current()
        if _targets_found():
            return result

        # Enumerate the binary dropdown options.
        trig = self._binary_dropdown_trigger(app_page)
        if trig is None:
            return result

        try:
            trig.click()
            options = [
                t.splitlines()[0].strip()
                for _, t in self._read_listbox_options(app_page)
                if t and t.splitlines()[0].strip()
            ]
            app_page.keyboard.press("Escape")
            app_page.wait_for_timeout(200)
        except Exception:
            return result

        for binary in options:
            if _targets_found():
                break
            trig2 = self._binary_dropdown_trigger(app_page)
            if trig2 is None:
                break
            # Skip if this binary is already the selected one.
            try:
                current_label = (trig2.inner_text() or "").splitlines()[0].strip()
            except Exception:
                current_label = ""
            if current_label == binary:
                continue
            try:
                trig2.click()
                # EXACT match: a binary name can be a substring of
                # another (e.g. 'APK1' vs 'APK1_fos4'), so a non-exact
                # match would wrongly select the longer one and never
                # switch to the intended binary. Prefer an exact option;
                # fall back to contains only if no exact option exists.
                exact_opt = app_page.get_by_role(
                    "option", name=binary, exact=True
                )
                if exact_opt.count() > 0:
                    exact_opt.first.click(timeout=5000)
                else:
                    app_page.get_by_role(
                        "option", name=binary, exact=False
                    ).first.click(timeout=5000)
            except Exception:
                try:
                    app_page.keyboard.press("Escape")
                except Exception:
                    pass
                continue

            # Wait for the new binary's Asset ID to render (the Asset ID
            # is unique per binary, so it always changes). Different
            # binaries CAN legitimately share the same Asset SHA1, so we
            # do NOT wait on the sha1 changing. A brief settle after the
            # id changes lets the sha1/sha256 fields catch up.
            prev_ids = set(result.keys())
            self._poll_until(
                app_page,
                lambda prev=prev_ids: (
                    self._current_asset_fields(app_page)[0] not in prev
                    and self._current_asset_fields(app_page)[0] != ""
                ),
                timeout_ms=8000,
            )
            app_page.wait_for_timeout(400)  # let sha1/sha256 settle
            _record_current()

        return result

    # -----------------------------------------------------------------
    # Orchestration for one (SKU, version) -> assetid -> sha1 map
    # -----------------------------------------------------------------

    def collect_version_sha1_map(self, app_page, sku, version,
                                 target_assetids, excel_date=None):
        """
        For a SKU/version, walk the certification workflows (nearest
        date first) and collect { assetid : (sha1, sha256) } until all
        `target_assetids` are found or all workflows are exhausted.

        Returns the collected map (possibly partial). Returns an empty
        map if the version's workflow tab could not be opened.
        """
        collected = {}
        targets = {str(a).strip() for a in target_assetids if str(a).strip()}

        if not self.open_cert_workflow(app_page, sku, version):
            self.log(f"    v{version}: cert workflow tab unavailable.")
            return collected

        workflows = self.read_workflow_rows(app_page)
        self.log(f"    v{version}: {len(workflows)} SECURITY workflow(s).")
        ordered = self.order_workflows_by_date(workflows, excel_date)

        for wf in ordered:
            if targets and targets.issubset(collected.keys()):
                break

            # Re-open the tab fresh before each workflow (SPA Back can be
            # unreliable; a clean navigation is safest).
            if not self.open_cert_workflow(app_page, sku, version):
                break

            if not self.click_see_details(app_page, wf["index"]):
                self.log(f"      wf {wf['wf_id'][:8]}: See Details failed.")
                continue

            if not self.has_manual_security_group(app_page):
                self.log(f"      wf {wf['wf_id'][:8]}: no SECURITY_GROUP.")
                continue

            if not self.click_security_group_show_results(app_page):
                self.log(f"      wf {wf['wf_id'][:8]}: Show Results failed.")
                continue

            found = self.collect_asset_sha1_map(app_page, targets)
            self.log(f"      wf {wf['wf_id'][:8]}: {len(found)} asset(s).")
            for aid, pair in found.items():
                if aid not in collected or not collected[aid][0]:
                    collected[aid] = pair

        return collected

    # -----------------------------------------------------------------
    # Phase 2: Binary Files tab fallback (across a version window)
    # -----------------------------------------------------------------

    def _binary_files_url(self, sku, version):
        return (
            f"{self.ALP_URL}appDetails/sku/{sku}"
            f"/version/{version}?SelectedTab=binaryFiles"
        )

    def open_binary_tab(self, app_page, sku, version):
        """
        Navigate to a version's Binary Files tab. Returns True if the
        malware panel / binary content rendered, False if unavailable
        (dialog dismissed) or it never rendered.
        """
        url = self._binary_files_url(sku, version)
        app_page.goto(url, wait_until="domcontentloaded")

        # Wait for the tab shell (binary selector / section) to render.
        ready = self._poll_until(
            app_page,
            lambda: self._binary_tab_ready(app_page),
        )
        if not ready and self._version_unavailable_showing(app_page):
            self._dismiss_blocking_dialog(app_page)
            return False
        if not ready:
            return False

        # The Malware Detection Results section is collapsed by default;
        # expand it so the Asset ID / SHA1 / SHA256 fields render.
        self._expand_malware_section(app_page)
        return True

    def _expand_malware_section(self, app_page):
        """
        Expand the 'Malware Detection Results' section if collapsed, then
        wait for the Asset ID field to appear.

        Uses the same proven approach as the ALP tool: find the section
        header, walk to its aria-expanded ancestor, and click to expand
        only if currently collapsed.
        """
        # Wait for the section header to exist.
        section = app_page.get_by_text(self.MALWARE_SECTION_LABEL, exact=True)
        if not self._poll_until(
            app_page,
            lambda: section.count() > 0,
            timeout_ms=self.MALWARE_PANEL_TIMEOUT_MS,
        ):
            return

        try:
            section.first.scroll_into_view_if_needed()
        except Exception:
            pass

        # Expand only if collapsed (never toggle an open panel closed).
        expander = section.first.locator(
            "xpath=ancestor-or-self::*[@aria-expanded][1]"
        )
        state = ""
        try:
            if expander.count() > 0:
                state = (expander.first.get_attribute("aria-expanded") or "")
            if state.lower() != "true":
                section.first.click()
        except Exception:
            try:
                section.first.click()
            except Exception:
                pass

        # Head start for the expand, then poll for EITHER an Asset ID
        # value OR the "no malware detection results available" message.
        # Stopping on "no results" avoids waiting the full timeout on
        # binaries that simply have no malware panel data.
        app_page.wait_for_timeout(self.MALWARE_EXPAND_HEADSTART_MS)
        self._poll_until(
            app_page,
            lambda: (
                self._current_asset_fields(app_page)[0] != ""
                or self._no_malware_results(app_page)
            ),
            timeout_ms=self.MALWARE_PANEL_TIMEOUT_MS,
        )

    def _no_malware_results(self, app_page):
        """True if the panel shows 'no malware detection results available'."""
        try:
            return app_page.get_by_text(
                re.compile(
                    r"no\s+malware\s+detection\s+results\s+available",
                    re.IGNORECASE,
                )
            ).count() > 0
        except Exception:
            return False

    def _binary_tab_ready(self, app_page):
        """
        True when the Binary Files tab has rendered its malware panel
        (an Asset ID value present) or at least the binary selector.
        """
        try:
            return app_page.evaluate(
                """
                () => {
                  const idLabel = [...document.querySelectorAll('*')].find(
                    n => n.children.length === 0 && n.innerText
                         && n.innerText.trim() === 'Asset ID');
                  if (idLabel && idLabel.parentElement) {
                    const v = idLabel.parentElement.innerText
                        .replace('Asset ID','').trim();
                    if (/\\d{3,}/.test(v)) return true;
                  }
                  // Or the Binary Name selector is present.
                  return [...document.querySelectorAll('*')].some(
                    n => n.children.length === 0 && n.innerText
                         && n.innerText.trim() === 'Binary Name');
                }
                """
            )
        except Exception:
            return False

    def _binary_tab_dropdown_trigger(self, app_page):
        """
        The binary selector on the Binary Files tab. Only two listbox
        triggers exist here (version + binary); the binary one is the
        trigger that is NOT the version (version text has '(N)').
        """
        triggers = app_page.locator(self.LISTBOX_TRIGGER)
        for i in range(triggers.count()):
            trig = triggers.nth(i)
            try:
                text = (trig.inner_text() or "").strip()
            except Exception:
                text = ""
            first = text.splitlines()[0].strip() if text else ""
            if not first or re.search(r"\(\d+\)", first):
                continue
            return trig
        return None

    def collect_binary_tab_assets(self, app_page, targets=None):
        """
        On a Binary Files tab, read the malware-panel Asset ID / SHA1 /
        SHA256 for each binary in the Binary Name dropdown.
        Returns { asset_id : (sha1, sha256) }. Reads the landed binary
        first, then cycles the rest, stopping when `targets` are found.
        """
        result = {}
        targets = {str(t).strip() for t in (targets or []) if str(t).strip()}

        def _record():
            aid, s1, s256 = self._current_asset_fields(app_page)
            if aid:
                result[aid] = (s1, s256)
            return aid

        def _done():
            return bool(targets) and targets.issubset(result.keys())

        # Landed binary first (malware section already expanded by
        # open_binary_tab).
        _record()
        if _done():
            return result

        trig = self._binary_tab_dropdown_trigger(app_page)
        if trig is None:
            return result

        try:
            trig.click()
            options = [
                t.splitlines()[0].strip()
                for _, t in self._read_listbox_options(app_page)
                if t and t.splitlines()[0].strip()
            ]
            app_page.keyboard.press("Escape")
            app_page.wait_for_timeout(self.DROPDOWN_CLOSE_MS)
        except Exception:
            return result

        for binary in options:
            if _done():
                break
            trig2 = self._binary_tab_dropdown_trigger(app_page)
            if trig2 is None:
                break
            try:
                cur = (trig2.inner_text() or "").splitlines()[0].strip()
            except Exception:
                cur = ""
            if cur == binary:
                continue
            try:
                trig2.click()
                app_page.get_by_role(
                    "option", name=binary, exact=False
                ).first.click(timeout=5000)
            except Exception:
                try:
                    app_page.keyboard.press("Escape")
                except Exception:
                    pass
                continue

            prev_ids = set(result.keys())
            # After switching binary, the malware section may collapse
            # again; expand + wait for a NEW asset id OR the "no results"
            # message (so a binary with no malware data doesn't stall).
            self._expand_malware_section(app_page)
            self._poll_until(
                app_page,
                lambda prev=prev_ids: (
                    (self._current_asset_fields(app_page)[0] not in prev
                     and self._current_asset_fields(app_page)[0] != "")
                    or self._no_malware_results(app_page)
                ),
                timeout_ms=8000,
            )
            app_page.wait_for_timeout(self.BINARY_SWITCH_SETTLE_MS)
            _record()

        return result

    def get_non_beta_versions(self, app_page):
        """
        Version numbers whose label is NOT a beta / LiveAppTest build.
        The version dropdown labels look like:
            '13.4.5 (297) - LIVE'                      -> keep (297)
            '13.4.3 (296) (LiveAppTest - Beta) - LIVE' -> skip (beta)
            '13.3.3 (295) - ARCHIVED'                  -> keep (295)
        """
        numbers = []
        for number, _status, label in self.get_versions_with_status(app_page):
            if re.search(r"LiveAppTest|Beta", label, re.IGNORECASE):
                continue
            if number is not None and number not in numbers:
                numbers.append(number)
        return numbers

    def _version_window(self, versions, current, total=5):
        """
        Return at most `total` versions to check (including `current`),
        chosen from the actual version list by LIST POSITION and ordered
        current-first then nearest-outward:

          - middle  : current + neighbours balanced each side
                      (e.g. [5] -> 5, 4, 6, 3, 7)
          - lowest  : current + the next ones up   (e.g. 0 -> 0,1,2,3,4)
          - highest : current + the next ones down (e.g. 297 -> 297,295,
                      288,286,280 by list position)

        `versions` is the ALP list (newest-first). Beta versions are
        expected to already be filtered out by the caller. Never invents
        a version not in the list.
        """
        if not versions:
            return [current]

        if current in versions:
            idx = versions.index(current)
        else:
            # Anchor at the nearest-by-number position; still include
            # current first so it is checked.
            idx = min(
                range(len(versions)),
                key=lambda i: abs(versions[i] - current),
            )

        ordered = [current] if current in versions else [current]
        # Walk outward by index, nearest first, until we have `total`.
        d = 1
        while len(ordered) < total and (
            idx - d >= 0 or idx + d < len(versions)
        ):
            for j in (idx - d, idx + d):
                if 0 <= j < len(versions) and len(ordered) < total:
                    v = versions[j]
                    if v not in ordered:
                        ordered.append(v)
            d += 1
        return ordered

    def collect_binary_tab_sha1_map(self, app_page, sku, excel_version,
                                    target_assetids):
        """
        Phase 2 fallback: search the Binary Files tab across a +/-5
        window of EXISTING versions (Excel version first, nearest
        outward) for the target assetids. Returns { assetid: (sha1,
        sha256) } for those found (may be partial).
        """
        collected = {}
        targets = {str(a).strip() for a in target_assetids if str(a).strip()}

        # Get the app's version list (open the Excel version first so the
        # version dropdown is readable). Exclude beta / LiveAppTest
        # builds -- we don't want those in this tool.
        self.open_binary_tab(app_page, sku, excel_version)
        versions = self.get_non_beta_versions(app_page)

        if not versions:
            versions = [excel_version]
        elif excel_version not in versions:
            # Excel version itself is a beta / not listed; still include
            # it as the anchor so we at least check it.
            versions = versions + [excel_version]

        window = self._version_window(versions, excel_version, total=5)
        self.log(f"    Phase2 binary-tab versions: {window}")

        for version in window:
            if targets and targets.issubset(collected.keys()):
                break
            if not self.open_binary_tab(app_page, sku, version):
                self.log(f"      v{version}: binary tab unavailable.")
                continue
            found = self.collect_binary_tab_assets(app_page, targets)
            self.log(f"      v{version} binary tab: {len(found)} asset(s).")
            for aid, pair in found.items():
                if aid not in collected or not collected[aid][0]:
                    collected[aid] = pair

        return collected

    # -----------------------------------------------------------------
    # WK35: descend versions within a date window to find an assetid
    # -----------------------------------------------------------------

    def _version_workflow_dates(self, app_page, sku, version):
        """
        Open a version's Certification Workflow tab and return the list
        of its SECURITY workflows' dates (datetimes; None-dates dropped).
        Empty list if the tab could not be opened / no SECURITY workflows.
        """
        if not self.open_cert_workflow(app_page, sku, version):
            return []
        workflows = self.read_workflow_rows(app_page)
        return [wf["date"] for wf in workflows if wf.get("date")]

    def _read_all_versions(self, app_page, sku):
        """
        Return the app's non-beta version numbers, read reliably from a
        fully-rendered app page.

        The version dropdown is only populated once an app detail page
        has rendered, so we open the landed version's binary tab, wait
        for the Versions trigger to show a '(N)' label, then read the
        list. Falls back to whatever single version we can see.
        """
        # Land on a real app page so the version dropdown renders.
        try:
            app_page.goto(
                self._binary_files_url(sku, 0),
                wait_until="domcontentloaded",
            )
        except Exception:
            pass

        # Wait for the Versions trigger to carry a real '(N)' label.
        self._poll_until(
            app_page,
            lambda: self._versions_trigger_ready(app_page),
            timeout_ms=self.RENDER_TIMEOUT_MS,
        )

        versions = self.get_non_beta_versions(app_page)
        if versions:
            return versions

        # Fallback: parse the landed version from the URL.
        try:
            _sku, landed = self._parse_sku_and_version(app_page.url)
            return [landed]
        except Exception:
            return []

    def _versions_trigger_ready(self, app_page):
        """True once the Versions dropdown trigger shows a '(N)' label."""
        try:
            trig = app_page.locator(self.VERSIONS_TRIGGER)
            if trig.count() == 0:
                return False
            return bool(re.search(r"\(\d+\)", trig.first.inner_text()))
        except Exception:
            return False

    def find_asset_descending(self, app_page, sku, assetid,
                              date_lo, date_hi):
        """
        Starting from the landed version, descend through the app's
        non-beta versions looking for `assetid`. For each version whose
        SECURITY workflow date falls within [date_lo, date_hi]:
            1. check the Certification Workflow SECURITY_GROUP results,
            2. else check the Binary Files tab,
        for the target assetid. Stop descending once a version's
        workflow dates are all OLDER than date_lo (past the window).

        Returns (version, sha1, sha256) on a match, else (None, "", "").
        """
        target = str(assetid).strip()

        # Read the app's full non-beta version list. The version dropdown
        # is only reliably populated on a fully-rendered app page, so we
        # open a version's binary tab first and poll the dropdown until
        # it lists more than one version (or a timeout).
        versions = self._read_all_versions(app_page, sku)
        # Descending numeric order (newest first).
        versions = sorted(set(versions), reverse=True)

        self.log(f"  Descending versions (newest first): {versions}")
        descend = versions

        for version in descend:
            dates = self._version_workflow_dates(app_page, sku, version)

            if dates:
                newest = max(dates)
                oldest = min(dates)
                # Past the window: this version's workflows are all older
                # than the window start -> stop descending.
                if newest < date_lo:
                    self.log(f"    v{version}: workflows older than window "
                             f"({newest.date()}); stopping descent.")
                    break
                # Not yet in window (all newer than window end): skip down.
                if oldest > date_hi:
                    self.log(f"    v{version}: workflows newer than window "
                             f"({oldest.date()}); going lower.")
                    continue
                # Otherwise at least one workflow is within the window.

            self.log(f"  --- v{version}: checking for asset {target} ---")

            dstr = ", ".join(sorted({d.date().isoformat() for d in dates})) \
                if dates else "no SECURITY workflows"
            self.log(f"    v{version} workflow dates: {dstr}")

            # 1) Certification Workflow SECURITY_GROUP.
            cert = self.collect_version_sha1_map(
                app_page, sku, version, {target},
                excel_date=self._mid(date_lo, date_hi),
            )
            pair = cert.get(target)
            if pair and pair[0]:
                self.log(f"    >>> matched in cert workflow (v{version})")
                return version, pair[0], pair[1]
            self.log(f"    v{version}: asset not in cert workflow; "
                     f"checking binary tab.")

            # 2) Binary Files tab for this version.
            if self.open_binary_tab(app_page, sku, version):
                found = self.collect_binary_tab_assets(app_page, {target})
                pair = found.get(target)
                if pair and pair[0]:
                    self.log(f"    >>> matched in binary tab (v{version})")
                    return version, pair[0], pair[1]
                seen = ", ".join(sorted(found.keys())) or "none"
                self.log(f"    v{version}: asset not in binary tab "
                         f"(binary-tab asset ids seen: {seen}).")
            else:
                self.log(f"    v{version}: binary tab unavailable.")

        self.log(f"  assetid {target} not found in any in-window version.")
        return None, "", ""

    @staticmethod
    def _mid(date_lo, date_hi):
        """Midpoint date of the window (used to order workflows)."""
        try:
            return date_lo + (date_hi - date_lo) / 2
        except Exception:
            return date_lo
