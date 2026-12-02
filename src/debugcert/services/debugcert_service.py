"""
Debug Certificate collection service.

Given a debug-data Excel (package + SHA256 + optional App Name), this
service, for each row:

    1. Searches ALP by PACKAGE.
    2. Opens the app matching the Excel App Name (or the first result
       app when no App Name is given).
    3. Finds the binary whose Malware Detection Results "Asset SHA256"
       equals the Excel SHA256. It checks the binaries of the landed
       version first, then descends the app's non-beta versions (newest
       first) checking each version's binaries -- because the debug data
       carries no reliable version.
    4. On a match, reads the ESET Scan Result "Result Details" JSON and
       extracts the signing certificate issuer + subject genes from
       fastScanResult, storing each as a full JSON string.
    5. Also collects App Title / Live ASIN / Test ASIN / Version / ALP
       link from General Information.

All browser / session / search / binary-tab machinery is inherited from
FpService (which extends AlpService); this class only adds the ESET-JSON
extraction and the SHA256-descent finder.
"""

import json
import re

from fp.services.fp_service import FpService


# genes keys we want out of the ESET fastScanResult.
GENE_ISSUER = "signingCertificateIssuer"
GENE_SUBJECT = "signingCertificateSubject"

# Value written for a resolved binary that has no ESET result / gene.
NOT_FOUND = "NOT_FOUND"


class DebugCertService(FpService):

    # --- Speed overrides (debug-cert only) ------------------------------
    # These trim fixed "head start" sleeps. Correctness is unaffected:
    # every one of these delays is followed by a bounded poll that waits
    # for the real content, so shortening the head start only means the
    # poll starts sooner (it still waits if the page isn't ready yet).
    #
    # #1 General Information settle: this tool does NOT output app badges,
    #    which is the only reason the networkidle + settle wait exists.
    #    Disable it -> saves several seconds on every matched app. The
    #    fields we DO read (title/ASINs/version) have their own poll.
    GENERAL_INFO_NETWORKIDLE_MS = 0
    GENERAL_INFO_SETTLE_MS = 0
    # #2 Malware panel expand head start: 700ms -> 250ms (poll follows).
    MALWARE_EXPAND_HEADSTART_MS = 250
    # #3 Dropdown / binary-switch settles: trimmed (polls follow).
    BINARY_SWITCH_SETTLE_MS = 200
    DROPDOWN_CLOSE_MS = 120

    # -----------------------------------------------------------------
    # App selection by package + App Name
    # -----------------------------------------------------------------

    def open_app_for_package(self, package, app_name):
        """
        Search ALP by `package` and open ONE app page:
          - if `app_name` is given, open the result whose title matches
            it (case-insensitive, trimmed); if none match, fall back to
            the first result;
          - if `app_name` is blank, open the first result.

        Returns the opened app Page, or None if there were no results.
        """
        if self.page.is_closed():
            self.page = self.context.new_page()

        self.page.bring_to_front()
        self.search_package(package)

        apps = self.collect_result_apps()
        banner = self.get_result_count()
        self.log(f"  package {package!r}: {len(apps)} app(s) "
                 f"(banner: {banner})")

        if not apps:
            return None

        chosen = None
        want = (app_name or "").strip().lower()
        if want:
            for app in apps:
                if (app.get("title") or "").strip().lower() == want:
                    chosen = app
                    break
            if chosen is None:
                # Looser contains-match before giving up to first.
                for app in apps:
                    title = (app.get("title") or "").strip().lower()
                    if title and (want in title or title in want):
                        chosen = app
                        break
        if chosen is None:
            chosen = apps[0]
            if want:
                self.log(f"    App Name {app_name!r} not matched; "
                         f"using first app {chosen.get('title')!r}.")
        else:
            self.log(f"    opening app {chosen.get('title')!r}.")

        opened = self.open_result_apps([chosen])
        return opened[0] if opened else None

    # -----------------------------------------------------------------
    # ESET Result Details JSON extraction
    # -----------------------------------------------------------------

    def _eset_result_details_json(self, app_page):
        """
        Locate the ESET Scan Result block inside Malware Detection
        Results and return its parsed "Result Details" JSON (a dict), or
        None.

        The panel has one or more '<h3>Scan Result N</h3>' blocks; each
        block carries a 'Scan Result Source' (ESET / TREND_MICRO) and a
        'Result Details' whose value is a JSON string (usually in a
        <pre>). We read the JSON belonging to the ESET block.
        """
        raw = self._collect_json_candidates(app_page)

        candidates = raw or []
        if not candidates:
            return None

        # Prefer the block whose surrounding context names ESET.
        eset = [c for c in candidates if (c.get("source") or "") == "ESET"]
        # Fall back: the only JSON block, or any block that itself
        # contains the signing-cert gene keys (that's the ESET payload).
        ordered = eset + [c for c in candidates if c not in eset]

        for c in ordered:
            text = c.get("text") or ""
            data = self._safe_json(text)
            if data is None:
                continue
            # The ESET payload is the one carrying fastScanResult /
            # objectDna genes. If context said ESET, accept directly;
            # otherwise require the gene structure to be present.
            if c.get("source") == "ESET":
                return data
            if self._has_signing_genes(data):
                return data

        return None

    def _collect_json_candidates(self, app_page):
        """Return all page JSON-looking <pre> blocks + their source tag."""
        raw = app_page.evaluate(
            r"""
            () => {
              // Collect candidate JSON text from every <pre> whose text
              // parses as JSON, paired with nearby "source" context so
              // we can pick the ESET one.
              const pres = [...document.querySelectorAll('pre')];
              const looksJson = (t) => {
                if (!t) return false;
                const s = t.trim();
                return (s.startsWith('{') && s.endsWith('}'))
                    || (s.startsWith('[') && s.endsWith(']'));
              };

              // For each <pre>, walk up to find a container whose text
              // mentions the scan source, so we can tell ESET apart from
              // TREND_MICRO.
              const sourceOf = (el) => {
                let node = el;
                for (let up = 0; up < 8 && node; up++) {
                  const txt = (node.innerText || '');
                  if (/ESET/i.test(txt)) return 'ESET';
                  if (/TREND[_ ]?MICRO/i.test(txt)) return 'TREND_MICRO';
                  node = node.parentElement;
                }
                return '';
              };

              const out = [];
              for (const pre of pres) {
                const t = pre.innerText || pre.textContent || '';
                if (looksJson(t)) {
                  out.push({ source: sourceOf(pre), text: t.trim() });
                }
              }
              return out;
            }
            """
        )
        return raw or []

    def _dump_malware_panel(self, app_page):
        """
        Diagnostic: when the ESET JSON can't be found, dump the Malware
        Detection Results region (innerText + a trimmed outerHTML) to a
        file so we can see the real DOM structure. Written next to the
        log file (or CWD). Best-effort; never raises.
        """
        try:
            info = app_page.evaluate(
                r"""
                () => {
                  // Find the Malware Detection Results section container.
                  const all = [...document.querySelectorAll('*')];
                  const header = all.find(n =>
                    n.children.length === 0 && n.innerText
                    && n.innerText.trim() === 'Malware Detection Results');
                  let root = header;
                  for (let up = 0; up < 6 && root && root.parentElement; up++) {
                    root = root.parentElement;
                  }
                  root = root || document.body;

                  const preCount = document.querySelectorAll('pre').length;
                  const preSamples = [...document.querySelectorAll('pre')]
                    .slice(0, 4)
                    .map(p => (p.innerText || '').slice(0, 300));

                  return {
                    text: (root.innerText || '').slice(0, 8000),
                    html: (root.outerHTML || '').slice(0, 20000),
                    preCount,
                    preSamples,
                    url: location.href,
                  };
                }
                """
            )
        except Exception as exc:
            self.log(f"    (panel dump failed: {exc})")
            return

        try:
            base = getattr(self, "log_file", None)
            base_name = getattr(base, "name", "") if base else ""
            from pathlib import Path
            from datetime import datetime
            stamp = datetime.now().strftime("%H%M%S")
            if base_name:
                out = Path(base_name).with_name(
                    f"malware_panel_dump_{stamp}.txt"
                )
            else:
                out = Path(f"malware_panel_dump_{stamp}.txt")
            with open(out, "w", encoding="utf-8") as fh:
                fh.write(f"URL: {info.get('url')}\n")
                fh.write(f"<pre> count on page: {info.get('preCount')}\n")
                fh.write("---- <pre> samples ----\n")
                for i, s in enumerate(info.get("preSamples") or []):
                    fh.write(f"[pre {i}] {s!r}\n")
                fh.write("\n---- PANEL innerText ----\n")
                fh.write(info.get("text") or "")
                fh.write("\n\n---- PANEL outerHTML (trimmed) ----\n")
                fh.write(info.get("html") or "")
            self.log(f"    (dumped malware panel DOM to {out})")
        except Exception as exc:
            self.log(f"    (panel dump write failed: {exc})")

    @staticmethod
    def _safe_json(text):
        """Parse `text` as JSON; return dict/list or None on failure."""
        try:
            return json.loads(text)
        except Exception:
            # Some cells embed the JSON with surrounding whitespace or a
            # trailing label; try to slice the outermost {...}.
            try:
                start = text.index("{")
                end = text.rindex("}")
                return json.loads(text[start:end + 1])
            except Exception:
                return None

    @staticmethod
    def _iter_genes(data):
        """
        Yield the gene objects from the ESET scan result. Each gene is a
        single-key dict.

        The signing-certificate genes (signingCertificateIssuer /
        signingCertificateSubject) live under:
            deepScanResult.objectDna.genes
        The fastScanResult in this payload has NO objectDna/genes, so we
        read deepScanResult first. We still fall back to any 'genes'
        list found anywhere in the payload, so this is robust to either
        section carrying the genes.
        """
        if not isinstance(data, dict):
            return

        genes = None

        # 1) Preferred: deepScanResult.objectDna.genes (where the signing
        #    certificate genes actually are).
        deep = data.get("deepScanResult")
        if isinstance(deep, dict):
            dna = deep.get("objectDna")
            if isinstance(dna, dict) and isinstance(dna.get("genes"), list):
                genes = dna["genes"]

        # 2) Then fastScanResult.overallResult.objectDna.genes.
        if genes is None:
            fast = data.get("fastScanResult")
            if isinstance(fast, dict):
                overall = fast.get("overallResult")
                if isinstance(overall, dict):
                    dna = overall.get("objectDna")
                    if isinstance(dna, dict) and \
                            isinstance(dna.get("genes"), list):
                        genes = dna["genes"]

        # 3) Last resort: the first 'genes' list found anywhere.
        if genes is None:
            genes = DebugCertService._find_first_list(data, "genes")

        if isinstance(genes, list):
            for g in genes:
                if isinstance(g, dict):
                    yield g

    @staticmethod
    def _find_first_list(obj, key):
        """Depth-first search for the first value at `key` that is a list."""
        stack = [obj]
        while stack:
            cur = stack.pop()
            if isinstance(cur, dict):
                for k, v in cur.items():
                    if k == key and isinstance(v, list):
                        return v
                    if isinstance(v, (dict, list)):
                        stack.append(v)
            elif isinstance(cur, list):
                stack.extend(cur)
        return None

    @classmethod
    def _has_signing_genes(cls, data):
        """True if the parsed ESET JSON carries either signing gene."""
        for gene in cls._iter_genes(data):
            if GENE_ISSUER in gene or GENE_SUBJECT in gene:
                return True
        return False

    def extract_signing_certificates(self, app_page):
        """
        Read the ESET Result Details JSON on the current binary page and
        return (issuer_json, subject_json) where each is the FULL JSON
        string of the matching gene object, or NOT_FOUND if absent.
        """
        data = self._eset_result_details_json(app_page)
        if data is None:
            self.log("    ESET Result Details JSON not found.")
            if getattr(self, "log_file", None) is not None:
                self._dump_malware_panel(app_page)
            return NOT_FOUND, NOT_FOUND

        issuer = NOT_FOUND
        subject = NOT_FOUND
        for gene in self._iter_genes(data):
            if GENE_ISSUER in gene and issuer == NOT_FOUND:
                # Store the full gene object as JSON (compact, stable
                # key order preserved as-is from source).
                issuer = json.dumps(gene, ensure_ascii=False)
            if GENE_SUBJECT in gene and subject == NOT_FOUND:
                subject = json.dumps(gene, ensure_ascii=False)

        # We found and parsed a JSON payload but neither signing gene was
        # present -- dump the parsed JSON so we can see its real shape /
        # key names and fix the extraction.
        if issuer == NOT_FOUND and subject == NOT_FOUND:
            self.log("    ESET JSON found but signing genes missing.")
            # Diagnostic dumps only when a log file is attached (off by
            # default -- normal runs produce only the output Excel).
            if getattr(self, "log_file", None) is not None:
                self._dump_found_json(data)
                self._dump_all_candidates(app_page)
                self._dump_malware_panel(app_page)

        return issuer, subject

    def _dump_all_candidates(self, app_page):
        """Dump every JSON-looking <pre> block + its detected source."""
        try:
            from pathlib import Path
            from datetime import datetime
            cands = self._collect_json_candidates(app_page)
            base = getattr(self, "log_file", None)
            base_name = getattr(base, "name", "") if base else ""
            stamp = datetime.now().strftime("%H%M%S")
            if base_name:
                out = Path(base_name).with_name(
                    f"eset_candidates_{stamp}.txt"
                )
            else:
                out = Path(f"eset_candidates_{stamp}.txt")
            with open(out, "w", encoding="utf-8") as fh:
                fh.write(f"candidate count: {len(cands)}\n")
                for i, c in enumerate(cands):
                    fh.write(f"\n==== candidate {i} "
                             f"source={c.get('source')!r} ====\n")
                    fh.write((c.get("text") or "")[:6000])
                    fh.write("\n")
            self.log(f"    (dumped {len(cands)} JSON candidate(s) to {out})")
        except Exception as exc:
            self.log(f"    (candidate dump failed: {exc})")

    def _dump_found_json(self, data):
        """Write the parsed ESET JSON that lacked the signing genes."""
        try:
            from pathlib import Path
            from datetime import datetime
            base = getattr(self, "log_file", None)
            base_name = getattr(base, "name", "") if base else ""
            stamp = datetime.now().strftime("%H%M%S")
            if base_name:
                out = Path(base_name).with_name(f"eset_json_dump_{stamp}.json")
            else:
                out = Path(f"eset_json_dump_{stamp}.json")
            with open(out, "w", encoding="utf-8") as fh:
                json.dump(data, fh, ensure_ascii=False, indent=2)
            self.log(f"    (dumped parsed ESET JSON to {out})")
        except Exception as exc:
            self.log(f"    (ESET JSON dump failed: {exc})")

    # -----------------------------------------------------------------
    # Find the binary whose Asset SHA256 == the Excel SHA256
    # -----------------------------------------------------------------

    def _current_asset_sha256(self, app_page):
        """Asset SHA256 for the currently-shown binary (lowercase) or ''."""
        return self._current_asset_fields(app_page)[2]

    def _match_in_current_version(self, app_page, sku, version, target):
        """
        On the (already-open) Binary Files tab of `version`, cycle its
        binaries looking for one whose Asset SHA256 == `target`. On a
        match, leave the page ON that binary and return the binary name;
        else return None.
        """
        target = target.strip().lower()

        # Landed binary first (malware section already expanded by
        # open_binary_tab).
        landed = self.current_binary_name(app_page)
        if self._current_asset_sha256(app_page) == target:
            self.log(f"    v{version}/{landed}: SHA256 match (landed).")
            return landed or "?"

        # Enumerate the other binaries via the dropdown.
        trig = self._binary_tab_dropdown_trigger(app_page)
        if trig is None:
            return None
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
            return None

        for binary in options:
            if binary == landed:
                continue
            trig2 = self._binary_tab_dropdown_trigger(app_page)
            if trig2 is None:
                break
            try:
                cur = (trig2.inner_text() or "").splitlines()[0].strip()
            except Exception:
                cur = ""
            if cur == binary:
                pass
            else:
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

            # Re-expand malware section (it can collapse after switching)
            # and wait for the SHA256 to render OR a no-results message.
            self._expand_malware_section(app_page)
            self._poll_until(
                app_page,
                lambda: (
                    self._current_asset_sha256(app_page) != ""
                    or self._no_malware_results(app_page)
                ),
                timeout_ms=8000,
            )
            sha = self._current_asset_sha256(app_page)
            if sha == target:
                self.log(f"    v{version}/{binary}: SHA256 match.")
                return binary

        return None

    def find_binary_by_sha256(self, app_page, target_sha256):
        """
        Locate the binary whose Asset SHA256 == target_sha256 by checking
        the landed version's binaries first, then descending the app's
        non-beta versions (newest first).

        On a match, leaves `app_page` on that binary's Binary Files tab
        (malware section expanded) and returns
            {"sku": sku, "version": version, "binary": binary}.
        Returns None if no version/binary matches.
        """
        target = target_sha256.strip().lower()
        sku, landed_version = self._parse_sku_and_version(app_page.url)
        self.log(f"  SKU={sku} landed v{landed_version} "
                 f"target SHA256={target}")

        # Read the app's non-beta versions from a fully-rendered page.
        versions = self._read_all_versions(app_page, sku)
        versions = sorted(set(versions), reverse=True)  # newest first
        if landed_version not in versions:
            versions = [landed_version] + versions
        self.log(f"  versions to scan (newest first): {versions}")

        for version in versions:
            if not self.open_binary_tab(app_page, sku, version):
                self.log(f"    v{version}: binary tab unavailable.")
                continue
            binary = self._match_in_current_version(
                app_page, sku, version, target
            )
            if binary is not None:
                # Ensure we are parked on the matching binary so the
                # caller can read its ESET JSON straight away.
                self.open_binary_files(app_page, sku, version, binary)
                self._expand_malware_section(app_page)
                # Read the matched binary's Asset SHA1 while parked here.
                sha1 = self._current_asset_fields(app_page)[1]
                return {
                    "sku": sku,
                    "version": version,
                    "binary": binary,
                    "sha1": sha1,
                }

        self.log(f"  SHA256 {target} not found in any version.")
        return None

    # -----------------------------------------------------------------
    # Per-row orchestration
    # -----------------------------------------------------------------

    def process_row(self, package, app_name, sha256):
        """
        Full flow for one Excel row. Returns (values, status) where
        `values` is a dict keyed by the result columns.

        On success: cert JSON + app fields. On any miss: MANUAL_CHECK in
        the result-bearing columns (caller writes them as-is).
        """
        from debugcert.excel_debugcert import RESULT_COLUMNS, MANUAL_CHECK

        def manual(reason):
            values = {c: MANUAL_CHECK for c in RESULT_COLUMNS}
            # Preserve the input identity columns.
            values["Package"] = package
            values["sha256"] = sha256
            values["App_Name"] = app_name or MANUAL_CHECK
            return values, reason

        app_page = self.open_app_for_package(package, app_name)
        if app_page is None:
            return manual("NO APPS -> MANUAL_CHECK")

        try:
            match = self.find_binary_by_sha256(app_page, sha256)
            if match is None:
                return manual("NO SHA256 MATCH -> MANUAL_CHECK")

            issuer, subject = self.extract_signing_certificates(app_page)

            info = self.collect_general_info(
                app_page, match["sku"], match["version"]
            )

            values = {
                "Package": package,
                "sha256": sha256,
                "Asset_SHA1": match.get("sha1") or "NA",
                # Prefer the ALP title; fall back to the Excel App Name.
                "App_Name": info.get("App_Title") or app_name or "",
                "Live_ASIN": info.get("Live_ASIN", ""),
                "Test_ASIN": info.get("Test_ASIN", ""),
                "Version": match["version"],
                "App_Status": info.get("Version_Status") or "NA",
                "ALP_Link": info.get("ALP_Link", ""),
                "signingCertificateIssuer": issuer,
                "signingCertificateSubject": subject,
            }
            status = (
                f"MATCH {match['sku']} v{match['version']}/"
                f"{match['binary']} -> {values['App_Name']}"
            )
            return values, status
        finally:
            # Close the app tab; never close the main search page.
            if app_page is not self.page:
                try:
                    app_page.close()
                except Exception:
                    pass
