from playwright.sync_api import sync_playwright, TimeoutError as PlaywrightTimeoutError


class MarsService:

    MARS_URL = "https://mars.trendmicro.com/login.html#/"
    SEARCH_URL = "https://mars.trendmicro.com/index.html#/searchapps"

    def __init__(self, verbose=False):
        self.playwright = None
        self.browser = None
        self.context = None

        # Search Apps page
        self.search_page = None

        # Current successful report page
        self.page = None

        # When False, suppress the step-by-step diagnostics so the
        # console stays minimal (one line per row from main.py).
        self.verbose = verbose

    def log(self, *args):
        """Print only when verbose (detailed diagnostics)."""
        if self.verbose:
            print(*args)

    def start(self):
        self.playwright = sync_playwright().start()

        self.browser = self.playwright.chromium.launch(
            headless=False
        )

        self.context = self.browser.new_context()

        self.search_page = self.context.new_page()

        self.search_page.goto(self.MARS_URL)

        print()
        print("Log into MARS in the opened browser if needed.")
        input(
            "When you reach the MARS Search Apps page, press Enter to start..."
        )

        # The user logs in manually.
        # We keep this same authenticated browser context.
        if "searchapps" not in self.search_page.url:
            self.search_page.goto(self.SEARCH_URL)
            self.search_page.wait_for_timeout(1500)

        self.log("MARS Search Apps page ready.")

    # =========================================================
    # SEARCH PAGE
    # =========================================================

    def _go_to_search_page(self):
        """
        Return to the existing MARS Search Apps page.

        We NEVER create a new browser or context here.
        """

        if self.search_page.is_closed():
            self.search_page = self.context.new_page()
            self.search_page.goto(self.SEARCH_URL)
            self.search_page.wait_for_timeout(1500)
            return

        if "searchapps" not in self.search_page.url:
            self.search_page.goto(self.SEARCH_URL)
            self.search_page.wait_for_timeout(1500)

    def _fill_sha256(self, sha256):
        """
        Put the SHA256 into the existing Search Apps input.
        """

        search_box = self.search_page.locator("input").first

        current_value = search_box.input_value()

        if current_value != sha256:
            search_box.fill(sha256)

    # =========================================================
    # ERROR DETECTION
    # =========================================================

    def _is_application_not_found(self, page):
        """
        Detect:

        Sorry, this Application is Not Found.
        """

        try:
            return (
                page.get_by_text(
                    "Sorry, this Application is Not Found.",
                    exact=True
                ).count()
                > 0
            )
        except Exception:
            return False

    def _is_no_apps_found(self, page):
        """
        Detect:

        No apps found.
        """

        try:
            return (
                page.get_by_text(
                    "No apps found.",
                    exact=True
                ).count()
                > 0
            )
        except Exception:
            return False

    # =========================================================
    # REPORT DETECTION
    # =========================================================

    def _wait_for_report_or_error(self, page):
        """
        Wait until the newly opened MARS tab becomes either:

        1. Application Not Found
        2. Actual application report

        Important:
        report.html alone is NOT considered success.
        """

        # Give the new tab time to load.
        try:
            page.wait_for_load_state(
                "domcontentloaded",
                timeout=10000
            )
        except PlaywrightTimeoutError:
            pass

        # Give the MARS application time to render.
        page.wait_for_timeout(2000)

        # -----------------------------------------------------
        # ERROR PAGE
        # -----------------------------------------------------

        if self._is_application_not_found(page):

            self.log(
                "MARS returned: Sorry, this Application is Not Found."
            )

            return "error"

        # -----------------------------------------------------
        # REAL REPORT
        # -----------------------------------------------------

        if "/report.html" in page.url:

            # Wait until the report content is actually present.
            try:
                page.get_by_role(
                    "heading",
                    name="Scan Summary"
                ).wait_for(
                    state="visible",
                    timeout=10000
                )

                return "success"

            except PlaywrightTimeoutError:
                # It is report.html, but MARS may still be rendering.
                pass

        # -----------------------------------------------------
        # Check once more after rendering delay.
        # -----------------------------------------------------

        page.wait_for_timeout(2000)

        if self._is_application_not_found(page):

            self.log(
                "MARS returned: Sorry, this Application is Not Found."
            )

            return "error"

        if "/report.html" in page.url:

            # If report content is visible now, it is success.
            if (
                page.get_by_role(
                    "heading",
                    name="Scan Summary"
                ).count()
                > 0
            ):
                return "success"

        return "unknown"

    # =========================================================
    # SHA256 SEARCH
    # =========================================================

    def search_sha256(self, sha256):
        """
        Search one SHA256.

        MARS behavior:

        CASE 1
        -------
        Search
            ↓
        No apps found.
            ↓
        NO NEW TAB
            ↓
        Click Search again


        CASE 2
        -------
        Search
            ↓
        New tab opens
            ↓
        Sorry, this Application is Not Found.
            ↓
        CLOSE THAT TAB
            ↓
        Return to Search Apps
            ↓
        Click Search again


        CASE 3
        -------
        Search
            ↓
        New tab opens
            ↓
        Actual application report
            ↓
        SUCCESS


        The browser remains open.
        The authenticated session remains alive.
        The same SHA256 is retried until a real report is found.
        """

        self.log("=" * 70)
        self.log(f"Searching SHA256: {sha256}")
        self.log("=" * 70)

        self._go_to_search_page()
        self._fill_sha256(sha256)

        # Safety cap: MARS scanning is asynchronous, so we retry the
        # same SHA256 (all three retry cases route back to this loop).
        # If it still has not produced a report after MAX_ATTEMPTS
        # tries, give up and let main.py move on to the next SHA256.
        attempts = 0
        MAX_ATTEMPTS = 4

        while True:

            attempts += 1
            if attempts > MAX_ATTEMPTS:
                self.log(
                    f"Giving up after {MAX_ATTEMPTS} attempts "
                    f"for SHA256: {sha256}"
                )
                return False

            # Make absolutely sure we are using the original
            # Search Apps tab.
            self._go_to_search_page()

            self._fill_sha256(sha256)

            self.log("Clicking Search...")

            # -------------------------------------------------
            # IMPORTANT
            #
            # Search can either:
            #
            # 1. Stay on the same page -> "No apps found."
            #
            # 2. Open a new tab -> report or error report.
            #
            # We explicitly capture the new tab.
            # -------------------------------------------------

            new_page = None

            try:

                with self.context.expect_page(
                    timeout=5000
                ) as page_info:

                    self.search_page.get_by_role(
                        "button",
                        name="Search"
                    ).click()

                new_page = page_info.value

            except PlaywrightTimeoutError:

                # No new tab opened.
                #
                # This is the "No apps found." case.
                self.log("No new tab opened.")

                self.search_page.wait_for_timeout(2000)

                if self._is_no_apps_found(self.search_page):
                    self.log("MARS returned: No apps found.")
                    self.log("Clicking Search again...")
                    continue

                # Sometimes MARS takes longer to respond.
                # Check again before deciding anything.
                self.search_page.wait_for_timeout(2000)

                if self._is_no_apps_found(self.search_page):
                    self.log("MARS returned: No apps found.")
                    self.log("Clicking Search again...")
                    continue

                self.log("No new tab and no result yet.")
                self.log("Clicking Search again...")
                continue

            # -------------------------------------------------
            # NEW TAB OPENED
            # -------------------------------------------------

            self.log("MARS opened a new tab.")

            result = self._wait_for_report_or_error(
                new_page
            )

            # -------------------------------------------------
            # ERROR TAB
            # -------------------------------------------------

            if result == "error":

                self.log("Closing the MARS error tab...")

                if not new_page.is_closed():
                    new_page.close()

                # IMPORTANT:
                # Search Apps tab remains alive.
                self.search_page.bring_to_front()

                self.log("Returned to Search Apps.")
                self.log("Clicking Search again...")

                continue

            # -------------------------------------------------
            # SUCCESS
            # -------------------------------------------------

            if result == "success":

                self.page = new_page

                self.page.bring_to_front()

                self.log("MARS application found. Report opened.")
                self.log(f"URL: {self.page.url}")

                return True

            # -------------------------------------------------
            # UNKNOWN NEW TAB
            # -------------------------------------------------

            self.log("MARS opened a tab, but it is not ready yet.")
            self.log("Closing that tab and retrying...")

            if not new_page.is_closed():
                new_page.close()

            self.search_page.bring_to_front()
            self.log("Clicking Search again...")

    # =========================================================
    # APP PROPERTIES
    # =========================================================

    def open_app_properties(self):
        """
        Open App Properties from the successful MARS report.
        """

        if not self.page:
            raise RuntimeError(
                "No successful MARS report page is available."
            )

        if self.page.is_closed():
            raise RuntimeError(
                "The MARS report page was closed."
            )

        self.page.bring_to_front()

        self.log("Opening App Properties...")

        # The report page contains the App Properties navigation
        # item on the right side.
        app_properties = self.page.get_by_text(
            "App Properties",
            exact=True
        ).first

        try:

            app_properties.wait_for(
                state="visible",
                timeout=10000
            )

        except PlaywrightTimeoutError:

            self.log("Could not find App Properties.")
            self.log(f"Current URL: {self.page.url}")

            raise

        app_properties.click()

        self.page.wait_for_timeout(1500)

        self.log("App Properties opened.")
        self.log(f"Current URL: {self.page.url}")


    def get_package_name(self):
        """
        Extract the Package Name from the App Properties section
        of the current successful MARS report.
        """

        if not self.page:
            raise RuntimeError(
                "No MARS report page is available."
            )

        if self.page.is_closed():
            raise RuntimeError(
                "The MARS report page is closed."
            )

        self.page.bring_to_front()

        self.log("Extracting Package Name...")

        # Find the row containing "Package Name".
        package_label = self.page.get_by_text(
            "Package Name",
            exact=True
        ).first

        package_label.wait_for(
            state="visible",
            timeout=10000
        )

        # The MARS App Properties layout places the value
        # beside the Package Name label.
        row = package_label.locator("xpath=..")

        cells = row.locator("xpath=./*")

        # First try the normal table-row structure.
        if cells.count() >= 2:

            package_name = cells.nth(1).inner_text().strip()

        else:

            # Fallback for MARS's slightly unusual HTML structure.
            package_name = package_label.locator(
                "xpath=following-sibling::*[1]"
            ).inner_text().strip()

        if not package_name:
            raise RuntimeError(
                "Package Name was found, but its value is empty."
            )

        self.log(f"Package Name extracted: {package_name}")

        return package_name

    def _app_property_value(self, label):
        """
        Read the value beside an App Properties label (e.g. 'App SHA1',
        'App SHA256', 'Version Code'), using the same row layout as the
        Package Name field. Returns '' if not found.
        """
        try:
            lbl = self.page.get_by_text(label, exact=True).first
            if lbl.count() == 0:
                return ""
            row = lbl.locator("xpath=..")
            cells = row.locator("xpath=./*")
            if cells.count() >= 2:
                return cells.nth(1).inner_text().strip()
            sibling = lbl.locator("xpath=following-sibling::*[1]")
            if sibling.count() > 0:
                return sibling.inner_text().strip()
        except Exception:
            pass
        return ""

    def get_app_name(self):
        """
        Read the app name from the report header:
            'MARS Scan Report for [ BrainPass ]' -> 'BrainPass'

        The label 'MARS Scan Report for' is in its own <span>; the
        '[ name ]' is a sibling, so we read the PARENT element's text
        (which contains the full 'MARS Scan Report for  [ BrainPass ]')
        and pull out what's between the brackets.
        """
        import re
        try:
            label = self.page.get_by_text(
                "MARS Scan Report for", exact=False
            ).first
            if label.count() == 0:
                return ""
            # Walk up to an ancestor whose text has the '[ ... ]'.
            node = label
            for _ in range(4):
                text = node.inner_text()
                m = re.search(r"\[\s*(.+?)\s*\]", text)
                if m:
                    return m.group(1).strip()
                node = node.locator("xpath=..")
        except Exception:
            pass
        return ""

    def get_app_properties(self):
        """
        Extract additional App Properties fields from the current MARS
        report (App Properties section must be open):

            App_Name      (report header, between the [ ] brackets)
            App_SHA1      (App Properties)
            App_SHA256    (App Properties)
            Version_Code  (App Properties)

        Returns a dict; missing fields come back as "".
        """
        if not self.page or self.page.is_closed():
            raise RuntimeError("No MARS report page is available.")

        self.page.bring_to_front()
        self.log("Extracting App Properties (name / sha1 / sha256 / version)...")

        props = {
            "App_Name": self.get_app_name(),
            "App_SHA1": self._app_property_value("App SHA1"),
            "App_SHA256": self._app_property_value("App SHA256"),
            "Version_Code": self._app_property_value("Version Code"),
        }
        # Any field we could not read -> "NA".
        for key, value in props.items():
            if not value or not str(value).strip():
                props[key] = "NA"

        self.log(f"App properties: {props}")
        return props

    def get_security_info(self):
        """
        Extract the security fields from the MARS report page (the same
        report page already open for the package extraction):

            Security_Risk_Level  (Scan Summary)
            Detection_Name        (Scan Summary)
            Privacy_Risk          (Security Information)
            Risks                 (Security Information; lines joined by ", ")

        Returns a dict. Missing fields come back as "".
        """

        if not self.page or self.page.is_closed():
            raise RuntimeError("No MARS report page is available.")

        self.page.bring_to_front()
        self.log("Extracting Security Information...")

        info = {
            "Security_Risk_Level": "",
            "Detection_Name": "",
            "Privacy_Risk": "",
            "Risks": "",
        }

        # --- Scan Summary: Security Risk ---
        # The cell reads 'Security Risk: Safe' (or ': PUA', etc.). Take
        # the text after the colon. The label 'Security Risk' is a span
        # inside a td whose full text is 'Security Risk: <value>'.
        try:
            risk_label = self.page.locator(
                "#ScanSummary",
            ).get_by_text("Security Risk", exact=False).first
            if risk_label.count() > 0:
                cell = risk_label.locator("xpath=ancestor-or-self::td[1]")
                cell_text = cell.inner_text().strip() if cell.count() > 0 \
                    else risk_label.inner_text().strip()
                if ":" in cell_text:
                    info["Security_Risk_Level"] = \
                        cell_text.split(":", 1)[1].strip()
                else:
                    # Fallback: value is the last span in the cell.
                    spans = cell.locator("span")
                    n = spans.count()
                    if n > 1:
                        info["Security_Risk_Level"] = \
                            spans.nth(n - 1).inner_text().strip()
        except Exception:
            pass

        # --- Scan Summary: Detection Name ---
        # Cell text is "Detection Name: <a>NAME</a> (FAKE)"; take the
        # value span (everything after the label).
        try:
            det_cell = self.page.locator(
                "#ScanSummary td",
                has_text="Detection Name",
            ).first
            if det_cell.count() > 0:
                span = det_cell.locator("span").first
                if span.count() > 0:
                    info["Detection_Name"] = span.inner_text().strip()
                else:
                    txt = det_cell.inner_text().strip()
                    info["Detection_Name"] = txt.replace(
                        "Detection Name:", "", 1
                    ).strip()
        except Exception:
            pass

        # --- Security Information: Privacy Risk ---
        # Row: <td>Privacy Risk</td> ... <td>Safe</td>
        try:
            pr_label = self.page.locator(
                "#SecurityInformation td",
                has_text="Privacy Risk",
            ).first
            if pr_label.count() > 0:
                row = pr_label.locator("xpath=ancestor::tr[1]")
                tds = row.locator("td")
                # The value is the last td in the row.
                n = tds.count()
                if n >= 2:
                    info["Privacy_Risk"] = tds.nth(n - 1).inner_text().strip()
        except Exception:
            pass

        # --- Security Information: Risks (possibly multiple lines) ---
        try:
            risk_label = self.page.locator(
                "#SecurityInformation td",
                has_text="Risks",
            ).first
            if risk_label.count() > 0:
                row = risk_label.locator("xpath=ancestor::tr[1]")
                # All value tds except the label td itself.
                value_tds = row.locator("td")
                lines = []
                for i in range(value_tds.count()):
                    t = value_tds.nth(i).inner_text().strip()
                    if t and t != "Risks":
                        lines.append(t)
                info["Risks"] = ", ".join(lines)
        except Exception:
            pass

        # Safe apps often have empty Detection/Risks (and sometimes
        # others). Represent any empty field as "NA" in the output.
        for key, value in info.items():
            if not value or not str(value).strip():
                info[key] = "NA"

        self.log(f"Security info: {info}")
        return info

    def close_current_report_tab(self):
        """
        Close only the current MARS report tab.

        Keep the original authenticated Search Apps tab open
        for processing the next SHA256.
        """

        self.log("Closing MARS report tab...")

        report_page = self.page
        search_page = None

        # Find the original Search Apps tab.
        for page in self.context.pages:
            if page != report_page and "searchapps" in page.url:
                search_page = page
                break

        if search_page is None:
            raise RuntimeError(
                "MARS Search Apps tab was not found."
            )

        # Close only the report tab.
        report_page.close()

        # Switch back to the authenticated Search Apps tab.
        self.page = search_page
        self.page.bring_to_front()

        self.log("Report tab closed. Returned to MARS Search Apps.")

    # =========================================================
    # CLOSE
    # =========================================================

    def close(self):
        """
        Close the complete MARS browser session.

        This is called only after the entire workflow is finished.
        """

        self.log("Closing MARS browser...")

        if self.context:
            self.context.close()

        if self.browser:
            self.browser.close()

        if self.playwright:
            self.playwright.stop()

        self.log("MARS browser closed.")