"""
ALP (App Lifecycle Portal / App Chakra) automation service.

Given a package name and its expected SHA256 (both coming from the
MARS flow via Excel), this service:

    1. Searches ALP for the package.
    2. Opens each result app.
    3. Finds the binary whose "Asset SHA256" (under Malware Detection
       Results) matches the expected SHA256. It checks the landed
       binary first, then the other binaries of that version, then a
       window of neighbouring versions (current +/- up to two).
    4. On a match, collects a few fields from General Information.

Notes
-----
- A PERSISTENT Chrome profile is used so the manual Midway login /
  device trust survives between runs. This is what grants access to
  the permission-gated Malware Detection Results section. Because it
  is a dedicated profile, the user's everyday Chrome does not need to
  be closed.
- No assumptions are made about binary naming (APK1 / AAB1 / ...);
  names are read exactly as ALP shows them.
"""

import re
from pathlib import Path

from playwright.sync_api import (
    sync_playwright,
    TimeoutError as PlaywrightTimeoutError,
)


# Fields collected from General Information (and Excel column names).
ALP_RESULT_COLUMNS = [
    "App_Title",
    "Live_ASIN",
    "Test_ASIN",
    "Match_Version",
    "Version_Status",
    "New_SHA256",
    "App_Tags",
    "ALP_Link",
]

# App-level badge keywords to capture into App_Tags (case-insensitive
# substring match). Badges not containing any of these are ignored.
APP_TAG_KEYWORDS = ("trophy", "top", "sparq", "trusted")


class AlpService:

    ALP_URL = "https://alp.appstore.amazon.dev/"

    # Dedicated persistent profile (separate from the user's everyday
    # Chrome). Created on first run in the workspace root.
    BROWSER_PROFILE_DIR = "alp_service_browser_profile"

    # Result app links look like:
    #   <a class="ALP_link" href="/appDetails/sku/MAS-7659991/version/0">
    APP_LINK_SELECTOR = 'a.ALP_link[href*="/appDetails/"]'

    # Versions dropdown lives inside span.version-list (stable class).
    VERSIONS_TRIGGER = 'span.version-list button[aria-haspopup="listbox"]'

    # AWS UI select triggers (Versions and Binary Name both use this).
    LISTBOX_TRIGGER = 'button[aria-haspopup="listbox"]'

    # Open listbox options rendered by AWS UI selects.
    LISTBOX_OPTION = 'ul[role="listbox"] li[role="option"]'

    # Malware Detection Results expander (matched by text).
    MALWARE_SECTION_LABEL = "Malware Detection Results"

    # If a package search returns more than this many result apps, we
    # skip it (flagged TOO_MANY_RESULTS) rather than opening them all.
    MAX_RESULT_APPS = 2

    # Bounded waits (milliseconds). We poll for actual rendered content
    # up to these limits, so the tool adapts to machine/network speed
    # without ever waiting indefinitely.
    RENDER_TIMEOUT_MS = 15000   # max wait for a page section to render
    POLL_INTERVAL_MS = 300      # how often to re-check while polling

    # The Malware Detection Results panel is ALWAYS present on a binary
    # page, so we wait generously for its header to render before giving
    # up -- important on slower machines / VPN connections.
    MALWARE_PANEL_TIMEOUT_MS = 30000

    # --- Tunable fixed "head start" delays (ms) -------------------------
    # These are short sleeps BEFORE polling begins. Polling (bounded by
    # the timeouts above) is what actually guarantees content is read
    # correctly, so these are padding that can be trimmed by subclasses
    # for speed WITHOUT affecting correctness. Defaults preserve the
    # original behaviour for existing tools.
    MALWARE_EXPAND_HEADSTART_MS = 700   # before polling asset fields
    BINARY_SWITCH_SETTLE_MS = 400       # after a binary changes (cert/sha)
    DROPDOWN_CLOSE_MS = 200             # after closing a listbox
    # General Information "settle": a networkidle wait + a fixed pause,
    # used only to let app badges render. Tools that don't collect
    # badges can disable this to save several seconds per matched app.
    GENERAL_INFO_NETWORKIDLE_MS = 5000
    GENERAL_INFO_SETTLE_MS = 800

    def __init__(self, verbose=False):
        self.playwright = None
        self.context = None
        self.page = None
        self.verbose = verbose

        # Diagnostic: set True the first time the Malware Detection
        # Results panel is actually seen. If it stays False for a whole
        # run, the account/session likely lacks the required access.
        self._malware_panel_seen = False

    # -----------------------------------------------------------------
    # Logging
    # -----------------------------------------------------------------

    def log(self, *args):
        """
        Emit a diagnostic line. Prints to console only when verbose, but
        ALWAYS writes to the log file if one has been attached via
        `self.log_file` (an open, writable text handle). This lets the
        console stay clean while a full reason-trail is captured on disk.
        """
        if self.verbose:
            print(*args)
        handle = getattr(self, "log_file", None)
        if handle is not None:
            try:
                handle.write(" ".join(str(a) for a in args) + "\n")
                handle.flush()
            except Exception:
                pass

    # -----------------------------------------------------------------
    # Session lifecycle
    # -----------------------------------------------------------------

    def start(self):
        """Launch a persistent Chrome context and wait for manual login."""

        self.playwright = sync_playwright().start()

        profile_path = Path(self.BROWSER_PROFILE_DIR).resolve()

        # channel="chrome" uses installed Google Chrome (not bundled
        # Chromium), which matters for corporate auth / device trust.
        self.context = self.playwright.chromium.launch_persistent_context(
            user_data_dir=str(profile_path),
            channel="chrome",
            headless=False,
            args=["--start-maximized"],
            no_viewport=True,
        )

        self.page = (
            self.context.pages[0]
            if self.context.pages
            else self.context.new_page()
        )

        self.page.goto(self.ALP_URL, wait_until="domcontentloaded")
        self.page.wait_for_timeout(3000)

        print()
        print("Log into ALP in the opened browser if needed.")
        input("When ALP is ready (search box visible), press Enter to start...")
        print()

    def close(self):
        """Close the ALP browser session."""
        if self.context:
            self.context.close()
        if self.playwright:
            self.playwright.stop()

    # -----------------------------------------------------------------
    # Search + result collection
    # -----------------------------------------------------------------

    def search_package(self, package_name):
        """
        Search ALP for the package (exact value).

        Navigates to the ALP home first: after a previous search the
        tab sits on the results page, which has no home search box.
        """
        self.page.goto(self.ALP_URL, wait_until="domcontentloaded")

        search_box = self.page.get_by_role("searchbox", name="Search")
        search_box.wait_for(state="visible", timeout=30000)
        search_box.fill(package_name)  # exact, no stripping

        search_button = self.page.get_by_role(
            "button", name="Search", exact=True
        )
        search_button.wait_for(state="visible", timeout=30000)
        search_button.click()

        # Wait (bounded) for the search to actually complete: either the
        # results banner appears, or result links render. Avoids reading
        # the count/results before they exist on slower connections.
        self._poll_until(
            self.page,
            lambda: (
                self.page.get_by_text("results returned", exact=False).count() > 0
                or self.page.get_by_text("result returned", exact=False).count() > 0
                or self.page.locator(self.APP_LINK_SELECTOR).count() > 0
            ),
        )

    def collect_result_apps(self):
        """Return a list of {title, href} for each result app."""
        try:
            self.page.wait_for_selector(
                self.APP_LINK_SELECTOR, timeout=15000
            )
        except PlaywrightTimeoutError:
            return []

        links = self.page.locator(self.APP_LINK_SELECTOR)
        apps = []
        for i in range(links.count()):
            link = links.nth(i)
            apps.append(
                {
                    "title": link.inner_text().strip(),
                    "href": link.get_attribute("href"),
                }
            )
        return apps

    def get_result_count(self):
        """
        Read the true result count from ALP's success banner, e.g.
        'Search completed successfully. 8926 results returned' -> 8926.

        This reflects the total across all pages, unlike counting the
        links on page 1. Returns None if the banner is not found.
        """
        try:
            banner = self.page.get_by_text(
                "results returned", exact=False
            )
            if banner.count() == 0:
                banner = self.page.get_by_text(
                    "result returned", exact=False
                )
            if banner.count() == 0:
                return None
            text = banner.first.inner_text()
            m = re.search(r"([\d,]+)\s+results?\s+returned", text)
            if m:
                return int(m.group(1).replace(",", ""))
        except Exception:
            pass
        return None

    def open_result_apps(self, apps):
        """Open each result app in a new tab; return the list of pages."""
        opened = []
        for app in apps:
            link = self.page.locator(
                f'{self.APP_LINK_SELECTOR}[href="{app["href"]}"]'
            ).first
            try:
                with self.context.expect_page(timeout=10000) as new_page_info:
                    link.click()
                app_page = new_page_info.value
                app_page.wait_for_load_state("domcontentloaded")
                opened.append(app_page)
            except PlaywrightTimeoutError:
                self.log("   No new tab opened for this app.")
            self.page.bring_to_front()
        return opened

    # -----------------------------------------------------------------
    # AWS UI listbox helpers
    # -----------------------------------------------------------------

    def _read_listbox_options(self, app_page):
        """Read the currently-open listbox options as [(index, text)]."""
        app_page.wait_for_selector(self.LISTBOX_OPTION, timeout=8000)
        options = app_page.locator(self.LISTBOX_OPTION)
        return [
            (i, options.nth(i).inner_text().strip())
            for i in range(options.count())
        ]

    def _binary_trigger(self, app_page):
        """
        Return the Binary Name dropdown trigger: the listbox trigger
        that is NOT the versions trigger. No naming assumptions.
        """
        triggers = app_page.locator(self.LISTBOX_TRIGGER)

        versions_text = ""
        vtrig = app_page.locator(self.VERSIONS_TRIGGER)
        if vtrig.count() > 0:
            versions_text = vtrig.first.inner_text().strip()

        for i in range(triggers.count()):
            trig = triggers.nth(i)
            if versions_text and trig.inner_text().strip() == versions_text:
                continue
            return trig
        return None

    def current_binary_name(self, app_page):
        """
        Return the binary name currently shown on the Binary Name
        trigger, retrying while it shows a transient loading string.
        """
        for _ in range(5):
            trig = self._binary_trigger(app_page)
            if trig is not None:
                text = trig.inner_text().strip()
                name = text.splitlines()[0].strip() if text else ""
                if name and not name.lower().startswith("loading"):
                    return name
            app_page.wait_for_timeout(800)
        return None

    def get_binaries(self, app_page):
        """Open the Binary Name dropdown and return the binary names."""
        trig = self._binary_trigger(app_page)
        if trig is None:
            return []

        trig.click()
        binaries = []
        try:
            for _, text in self._read_listbox_options(app_page):
                # Options can carry "<name>\nSelected <name>"; take line 1.
                name = text.splitlines()[0].strip() if text else ""
                if name and name not in binaries:
                    binaries.append(name)
        except PlaywrightTimeoutError:
            pass

        app_page.keyboard.press("Escape")
        app_page.wait_for_timeout(300)
        return binaries

    def get_versions(self, app_page):
        """Open the Versions dropdown; return version numbers, newest first."""
        trig = app_page.locator(self.VERSIONS_TRIGGER)
        if trig.count() == 0:
            return []

        trig.first.click()
        versions = []
        try:
            for _, text in self._read_listbox_options(app_page):
                number = self._parse_version_number(text)
                if number is not None:
                    versions.append(number)
        except PlaywrightTimeoutError:
            pass

        app_page.keyboard.press("Escape")
        app_page.wait_for_timeout(300)
        return versions

    def get_versions_with_status(self, app_page):
        """
        Open the Versions dropdown and return a list of
        (number, status, label) tuples, newest first. Status is the text
        after the last ' - ' in the option label (e.g. 'LIVE').

        Robust to a not-yet-ready trigger: waits for the trigger to
        attach, and retries opening the listbox a few times (the page
        may still be settling right after landing, or a SUPPRESSED app
        can render the control a beat late), so we don't return [] and
        lose the ability to descend versions.
        """
        # Wait (bounded) for the versions trigger to exist.
        try:
            app_page.wait_for_selector(
                self.VERSIONS_TRIGGER, timeout=8000
            )
        except PlaywrightTimeoutError:
            self.log("    [versions] trigger never appeared.")
            return []

        trig = app_page.locator(self.VERSIONS_TRIGGER)
        if trig.count() == 0:
            self.log("    [versions] trigger count 0.")
            return []

        result = []
        for attempt in range(3):
            try:
                trig.first.click()
            except Exception:
                app_page.wait_for_timeout(500)
                continue

            try:
                options = self._read_listbox_options(app_page)
            except PlaywrightTimeoutError:
                options = []

            for _, text in options:
                number = self._parse_version_number(text)
                status = self._parse_version_status(text)
                label = text.splitlines()[0].strip() if text else ""
                if number is not None:
                    result.append((number, status, label))

            # Close the listbox.
            try:
                app_page.keyboard.press("Escape")
            except Exception:
                pass
            app_page.wait_for_timeout(300)

            if result:
                break
            # Nothing read -> let the page settle and retry the open.
            self.log(f"    [versions] no options (attempt {attempt + 1}); "
                     f"retrying.")
            app_page.wait_for_timeout(800)

        return result

    @staticmethod
    def _is_clean_live(label):
        """
        True only for a CLEAN live version, e.g. '5.33.0 (556) - LIVE'.

        Excludes test/beta LIVE entries such as
        '5.33.1 (559) (LiveAppTest - Beta) - LIVE', which carry an extra
        parenthetical qualifier after the version-number parenthesis and
        whose Live ASIN is not actually published.

        Rule: status is exactly LIVE, and there is nothing between the
        version-number parenthesis '(NNN)' and the trailing '- LIVE'
        except optional whitespace.
        """
        # Must be a clean "(<digits>) - LIVE" ending, with no extra
        # "(...)" qualifier in between.
        return re.search(
            r"\(\d+\)\s*-\s*LIVE\s*$", label, re.IGNORECASE
        ) is not None

    def find_live_version(self, app_page):
        """
        Return the version number of the CLEAN LIVE version (the truly
        published one), or None. Test/beta LIVE entries are ignored.
        """
        for number, status, label in self.get_versions_with_status(app_page):
            if self._is_clean_live(label):
                return number
        return None

    # -----------------------------------------------------------------
    # Parsing helpers
    # -----------------------------------------------------------------

    @staticmethod
    def _parse_version_status(label):
        """
        '0.453 (0) - REJECTED' -> 'REJECTED' ; '1.0 (Beta) - LIVE' -> 'LIVE'.
        Returns the segment after the LAST ' - ', or '' if none.
        """
        if " - " in label:
            return label.rsplit(" - ", 1)[1].strip()
        return ""

    @staticmethod
    def _parse_version_number(label):
        """
        Extract the version number from a Versions-dropdown label.

        Handles both formats:
          '1.5.0 (5) - LIVE'   -> 5   (number inside the parentheses)
          '4 - ARCHIVED'       -> 4   (bare leading number, no parens)
        Prefers the parenthesised number; falls back to a leading
        integer before ' - STATUS'. Returns None if neither is found.
        """
        if not label:
            return None
        match = re.search(r"\((\d+)\)", label)
        if match:
            return int(match.group(1))
        bare = re.match(r"\s*(\d+)\s*-", label)
        if bare:
            return int(bare.group(1))
        return None

    @staticmethod
    def _parse_sku_and_version(app_url):
        """'/appDetails/sku/MAS-7629988/version/1' -> ('MAS-7629988', 1)."""
        m = re.search(r"/sku/([^/]+)/version/(\d+)", app_url)
        if not m:
            raise ValueError(f"Could not parse SKU/version from URL: {app_url}")
        return m.group(1), int(m.group(2))

    @staticmethod
    def compute_version_window(versions, current):
        """
        Given the ordered version list (newest first) and the current
        version, return the versions to check: the current version plus
        just ONE neighbour on each available side (one up, one down).

          - middle  -> current, one up, one down
          - highest -> current + one down
          - lowest  -> current + one up

        (Kept small deliberately: a wider window is much slower, and the
        LIVE-version fallback covers cases the narrow window misses.)
        """
        if current not in versions:
            return [current]

        index = versions.index(current)
        last = len(versions) - 1

        neighbour_indices = [index - 1, index + 1]

        ordered = [index] + [
            i for i in neighbour_indices if 0 <= i <= last
        ]

        result = []
        for i in ordered:
            v = versions[i]
            if v not in result:
                result.append(v)
        return result

    # How many versions BELOW the landed version to search (in addition
    # to one above), when hunting for the SHA256. ALP search almost
    # always lands on the highest version, so the match, if any, is
    # normally at or just below it.
    VERSIONS_BELOW = 5
    VERSIONS_ABOVE = 1

    @staticmethod
    def _is_beta_label(label):
        """
        True for test/beta version entries that must be skipped, e.g.
        '... (LiveAppTest - Beta) - LIVE' or any label mentioning
        'beta' / 'LiveAppTest'.
        """
        low = (label or "").lower()
        return ("beta" in low) or ("liveapptest" in low)

    @classmethod
    def compute_search_window(cls, versions_with_status, current):
        """
        Build the ordered list of versions to check for the SHA256:
        the landed (current) version, then ONE non-beta version above,
        then up to VERSIONS_BELOW non-beta versions below -- all drawn
        from the real version list (newest first).

        `versions_with_status` is a list of (number, status, label)
        tuples as returned by get_versions_with_status(). Beta /
        LiveAppTest entries are excluded from the neighbours (but the
        landed version itself is always checked first, since we are
        already on it).

        Returns a list of version numbers, in check order.
        """
        # Preserve newest-first order; drop beta entries for neighbours.
        numbers = [n for (n, _s, _l) in versions_with_status]
        non_beta = [
            n for (n, _s, l) in versions_with_status
            if not cls._is_beta_label(l)
        ]

        order = [current]  # always check landed first

        if current in numbers:
            idx = numbers.index(current)
            # ONE above: nearest non-beta with index < idx (higher ver).
            for i in range(idx - 1, -1, -1):
                v = numbers[i]
                if v in non_beta and v not in order:
                    order.append(v)
                    break
            # BELOW: next non-beta versions with index > idx.
            added_below = 0
            for i in range(idx + 1, len(numbers)):
                if added_below >= cls.VERSIONS_BELOW:
                    break
                v = numbers[i]
                if v in non_beta and v not in order:
                    order.append(v)
                    added_below += 1
        return order

    # -----------------------------------------------------------------
    # Binary Files navigation + SHA256 reading
    # -----------------------------------------------------------------

    def _poll_until(self, app_page, predicate, timeout_ms=None):
        """
        Poll `predicate()` (a no-arg callable returning bool) until it
        is True or the bounded timeout elapses. Returns True if the
        condition became true, False on timeout. Never waits forever.
        """
        if timeout_ms is None:
            timeout_ms = self.RENDER_TIMEOUT_MS

        waited = 0
        # Check immediately first, then poll at intervals.
        while True:
            try:
                if predicate():
                    return True
            except Exception:
                pass
            if waited >= timeout_ms:
                return False
            app_page.wait_for_timeout(self.POLL_INTERVAL_MS)
            waited += self.POLL_INTERVAL_MS

    def _dismiss_blocking_dialog(self, app_page):
        """
        Some pages show a modal dialog that intercepts clicks, e.g.
        "Requested version is unavailable ... currently being processed
        by Appstore Ingestion" with an OK button. Closing it opens the
        latest available version. If such a dialog is present, click its
        OK button so the page becomes interactable.

        Cheap and safe: returns immediately if no dialog is present.
        """
        try:
            dialog = app_page.locator('[role="dialog"]')
            if dialog.count() == 0:
                return False
            btn = dialog.first.get_by_role("button", name="Ok", exact=False)
            if btn.count() > 0:
                btn.first.click(timeout=3000)
                app_page.wait_for_timeout(500)
                return True
        except Exception:
            pass
        return False

    def _binary_content_present(self, app_page):
        """True if the real Binary Files content has rendered."""
        return (
            app_page.get_by_text("Binary Name", exact=False).count() > 0
            or app_page.get_by_text("Binary File", exact=False).count() > 0
        )

    def _version_unavailable_showing(self, app_page):
        """
        True if the "Requested version is unavailable / being processed
        by Appstore Ingestion" modal is currently on screen.
        """
        try:
            dialog = app_page.locator('[role="dialog"]')
            if dialog.count() == 0:
                return False
            txt = dialog.first.inner_text()
            return bool(
                re.search(r"version is unavailable", txt, re.IGNORECASE)
            )
        except Exception:
            return False

    def _open_and_check(self, app_page, target):
        """
        Navigate to a binary-files URL and resolve its state.

        Returns True  -> real binary content is present and usable.
                False -> the version genuinely has no binary content
                         (truly unavailable / still ingesting).

        Some SUPPRESSED / ARCHIVED versions pop a dialog that mentions
        "version is unavailable" but STILL render usable binary content
        behind it. So the dialog alone is NOT authoritative: we dismiss
        any dialog first, then decide purely on whether the binary
        content actually rendered. Content wins.
        """
        app_page.goto(target, wait_until="domcontentloaded")

        self._poll_until(
            app_page,
            lambda: (
                self._version_unavailable_showing(app_page)
                or self._binary_content_present(app_page)
            ),
        )

        # If a dialog is up, dismiss it -- but do NOT treat that as a
        # verdict. After dismissing, some versions reveal usable content.
        if self._version_unavailable_showing(app_page):
            self._dismiss_blocking_dialog(app_page)
            # Give the content a moment to settle after the dialog closes,
            # then re-check for real binary content.
            self._poll_until(
                app_page,
                lambda: self._binary_content_present(app_page),
                timeout_ms=5000,
            )

        # Content is the authoritative signal: usable only if the binary
        # files content actually rendered.
        return self._binary_content_present(app_page)

    def open_version_binary_files(self, app_page, sku, version):
        """
        Navigate to a version's Binary Files tab (no forced binary).

        Returns True if usable; False if the version is unavailable /
        being processed (modal dismissed, caller should skip it).
        """
        target = (
            f"{self.ALP_URL}appDetails/sku/{sku}"
            f"/version/{version}?SelectedTab=binaryFiles"
        )
        already = (
            f"/sku/{sku}/version/{version}" in app_page.url
            and "SelectedTab=binaryFiles" in app_page.url
            and app_page.get_by_text("Binary Name", exact=False).count() > 0
        )
        if already:
            return True

        ok = self._open_and_check(app_page, target)
        if not ok:
            self.log(f"    version {version}: no binary content "
                     f"(truly unavailable); skipping.")
        return ok

    def open_binary_files(self, app_page, sku, version, binary):
        """
        Navigate to a specific SKU / version / binary Binary Files tab.

        Returns True if usable; False (dismissing the modal) if the
        version is unavailable / being processed.
        """
        target = (
            f"{self.ALP_URL}appDetails/sku/{sku}"
            f"/version/{version}?SelectedTab=binaryFiles&binary={binary}"
        )
        already = (
            f"/sku/{sku}/version/{version}" in app_page.url
            and f"binary={binary}" in app_page.url
            and (
                app_page.get_by_text("Binary Name", exact=False).count() > 0
                or app_page.get_by_text("Binary File", exact=False).count() > 0
            )
        )
        if already:
            return True

        return self._open_and_check(app_page, target)

    def read_asset_sha256(self, app_page):
        """
        Expand Malware Detection Results and return the Asset SHA256 as
        a lowercase 64-char hex string, or None.

        Also records whether the Malware Detection Results section was
        present at all (self._malware_panel_seen). If it is never seen
        across a run, that usually indicates a permission/login problem
        rather than a genuine no-match.
        """
        # The "Malware Detection Results" section is ALWAYS present on a
        # binary page (it resolves to either an Asset SHA256 or the
        # "no results" message). So we wait patiently for the header to
        # render -- a slow machine/VPN may take a while. If it truly
        # never appears, something is wrong (page didn't load); we flag
        # that rather than silently mis-reading.
        section = app_page.get_by_text(self.MALWARE_SECTION_LABEL, exact=True)
        if not self._poll_until(
            app_page,
            lambda: section.count() > 0,
            timeout_ms=self.MALWARE_PANEL_TIMEOUT_MS,
        ):
            return None

        # We saw the panel at least once this run.
        self._malware_panel_seen = True

        section.first.scroll_into_view_if_needed()

        # ---- STEP A: expand the panel, based on its ACTUAL state ----
        # The expandable control is the ancestor carrying aria-expanded.
        # We click it ONLY if it is currently collapsed -- never toggle
        # an already-open panel closed (that hides the value). This is
        # state-based, independent of content-render timing.
        expander = section.first.locator(
            "xpath=ancestor-or-self::*[@aria-expanded][1]"
        )
        # Expand: click the header (the control that actually toggles the
        # panel), only if currently collapsed. Then give the expand a
        # brief moment to take effect before we start reading.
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

        # Give the expand animation/render a short guaranteed head start,
        # THEN poll for the content. The head start lets the expand take
        # effect; the poll then adapts to slow machines/networks so we
        # never read too early on a slow box and never wait a fixed-long
        # time on a fast one.
        app_page.wait_for_timeout(700)

        def sha_value():
            lbl = app_page.get_by_text("Asset SHA256", exact=True)
            if lbl.count() == 0:
                return None
            parent_text = lbl.first.locator("xpath=..").inner_text().strip()
            v = parent_text.replace("Asset SHA256", "").strip()
            if re.fullmatch(r"[A-Fa-f0-9]{64}", v):
                return v.lower()
            return None

        # Strict "no results" match -- the exact message ALP shows, so a
        # transient/partial page state during loading can't trigger a
        # false early exit. Requires the full phrase.
        no_results = app_page.get_by_text(
            re.compile(
                r"no\s+malware\s+detection\s+results\s+available",
                re.IGNORECASE,
            )
        )

        # A SHA256 is the definitive success signal. We prioritise it:
        # only accept "no results" if, after polling, still no SHA.
        def has_sha():
            return sha_value() is not None

        def no_results_final():
            try:
                return no_results.count() > 0
            except Exception:
                return False

        # Poll primarily for the SHA256 to appear. If the SHA never
        # appears within the window BUT the strict no-results message is
        # present, treat it as a genuine no-malware result.
        def content_ready():
            return has_sha() or no_results_final()

        self._poll_until(app_page, content_ready)

        # Give a SHA one more brief chance if we exited on no-results
        # while the page was still settling.
        result = sha_value()
        if result is None and not no_results_final():
            self._poll_until(app_page, has_sha, timeout_ms=4000)
            result = sha_value()

        return result

    def get_live_binary_sha256(self, app_page, sku, live_version):
        """
        For the LIVE version, check all its binaries and return the
        first binary SHA256 found in a malware-results panel.

        Returns the SHA256 (lowercase) if any live binary has a malware
        result, otherwise 'NO_MALWARE'.
        """
        # Land on the live version (no forced binary), read its binaries.
        self.open_version_binary_files(app_page, sku, live_version)

        # Landed binary first, then the rest.
        binaries = []
        landed = self.current_binary_name(app_page)
        if landed:
            binaries.append(landed)
        for b in self.get_binaries(app_page):
            if b not in binaries:
                binaries.append(b)

        for binary in binaries:
            if not self.open_binary_files(app_page, sku, live_version, binary):
                continue
            sha = self.read_asset_sha256(app_page)
            if sha:
                self.log(f"    live v{live_version}/{binary} SHA256 = {sha}")
                return sha

        return "NO_MALWARE"

    # -----------------------------------------------------------------
    # SHA256 matching
    # -----------------------------------------------------------------

    def find_matching_binary(self, app_page, target_sha256):
        """
        Find a binary whose Asset SHA256 matches target_sha256.

        Order: landed binary -> other binaries of the landed version ->
        neighbouring versions (each: landed binary first, then others).
        Returns a dict {sku, version, binary, sha256} or None.
        """
        target = target_sha256.strip().lower()
        sku, landed_version = self._parse_sku_and_version(app_page.url)
        self.log(f"  SKU={sku}  landed version={landed_version}")
        self.log(f"  Target SHA256 (Excel): {target}")

        # Capture the FULL version list NOW, from the freshly-landed app
        # page -- BEFORE any binary navigation. If the landed version is
        # mid-ingestion, opening its binaries can pop an "unavailable"
        # modal that then makes the versions dropdown unreadable; reading
        # it here first guarantees we can still descend later (STEP 3).
        versions_status = self.get_versions_with_status(app_page)
        self.log(f"  versions available: "
                 f"{[n for (n, _s, _l) in versions_status]}")

        checked = set()

        def check_binary(version, binary):
            key = (version, binary)
            if key in checked:
                return None
            checked.add(key)

            if not self.open_binary_files(app_page, sku, version, binary):
                self.log(f"    [v{version}/{binary}] did not render; skipping.")
                return None

            sha = self.read_asset_sha256(app_page)
            self.log(f"    [v{version}/{binary}] SHA256 = {sha}")

            if sha and sha == target:
                self.log(f"    >>> MATCH on version {version}, binary {binary}")
                return {
                    "sku": sku,
                    "version": version,
                    "binary": binary,
                    "sha256": sha,
                }
            return None

        # STEP 1 + 2: the landed version (landed binary, then the rest).
        self.log("  STEP 1: landed binary page")
        self.open_version_binary_files(app_page, sku, landed_version)
        landed_binary = self.current_binary_name(app_page)
        self.log(f"    Landed binary: {landed_binary}")
        if landed_binary:
            result = check_binary(landed_version, landed_binary)
            if result:
                return result

        current_binaries = self.get_binaries(app_page)
        self.log(f"  STEP 2: current version binaries = {current_binaries}")
        for binary in current_binaries:
            result = check_binary(landed_version, binary)
            if result:
                return result

        # STEP 3: search a bounded window of versions -- the landed
        # version (already done above), ONE non-beta version above, and
        # up to VERSIONS_BELOW non-beta versions below. ALP lands on the
        # highest version, so this catches the common case cheaply and
        # never scans hundreds of versions. Beta / LiveAppTest versions
        # are skipped; in-progress / unavailable versions are dismissed
        # (no hang) and skipped.
        #
        # Use the version list captured at landing. If that was empty
        # (dropdown unreadable at landing, e.g. a mid-ingestion modal),
        # try reading it again now as a fallback.
        if not versions_status:
            versions_status = self.get_versions_with_status(app_page)
            self.log(f"  (re-read versions at STEP 3: "
                     f"{[n for (n, _s, _l) in versions_status]})")
        window = self.compute_search_window(versions_status, landed_version)
        neighbours = [v for v in window if v != landed_version]
        self.log(f"  STEP 3: window versions to check = {neighbours} "
                 f"(landed={landed_version}, +{self.VERSIONS_ABOVE} above / "
                 f"-{self.VERSIONS_BELOW} below, beta excluded)")

        for version in neighbours:
            self.log(f"  --- Version {version} ---")
            # If this version is unavailable / being ingested, the modal
            # is dismissed and we skip it (do NOT re-read the fallback
            # page's binaries, which belong to another version).
            if not self.open_version_binary_files(app_page, sku, version):
                self.log(f"    version {version} skipped (unavailable).")
                continue

            landed = self.current_binary_name(app_page)
            self.log(f"    Landed binary: {landed}")
            if landed:
                result = check_binary(version, landed)
                if result:
                    return result

            for binary in self.get_binaries(app_page):
                result = check_binary(version, binary)
                if result:
                    return result

        self.log("  No matching binary found in the version window.")
        return None

    # -----------------------------------------------------------------
    # General Information collection
    # -----------------------------------------------------------------

    @staticmethod
    def _text_field_value(app_page, label_text):
        """
        Plain-text field value (e.g. App Title).

        Structure (stable):
            <div>                        <- field wrapper
              <div>App Title</div>       <- label
              <div>...Copy button...</div>
              VALUE                      <- bare text node (direct child)
            </div>

        We locate the exact label <div>, take its parent (the wrapper),
        and read only the wrapper's DIRECT text nodes -- which is exactly
        the value, with no dependence on hashed classes or the Copy
        button. Falls back to the label/Copy-stripping approach if the
        structure differs.
        """
        # Match a div whose exact text is the label.
        label = app_page.locator(
            f"xpath=//div[normalize-space(text())='{label_text}']"
        )
        if label.count() == 0:
            # Fallback: any element with that exact text.
            label = app_page.get_by_text(label_text, exact=True)
            if label.count() == 0:
                return ""

        wrapper = label.first.locator("xpath=..")
        try:
            # Concatenate only the wrapper's direct text-node children.
            value = wrapper.evaluate(
                "el => Array.from(el.childNodes)"
                ".filter(n => n.nodeType === Node.TEXT_NODE)"
                ".map(n => n.textContent).join('').trim()"
            )
            if value:
                return value.strip()
        except Exception:
            pass

        # Fallback: whole-wrapper text minus label and Copy.
        text = wrapper.inner_text().strip()
        return text.replace(label_text, "", 1).replace("Copy", "").strip()

    @staticmethod
    def _asin_field_value(app_page, label_text):
        """ASIN from the /gp/product/ link in the field's group only."""
        label = app_page.get_by_text(label_text, exact=True)
        if label.count() == 0:
            return ""
        group = label.first.locator(
            "xpath=ancestor::div[.//a[contains(@href,'/gp/product/')]][1]"
        )
        if group.count() == 0:
            return ""
        link = group.first.locator('a[href*="/gp/product/"]')
        if link.count() == 0:
            return ""
        return link.first.inner_text().strip()

    def collect_general_info(self, app_page, sku, version):
        """Navigate to General Information for the matched version; collect fields."""
        target = (
            f"{self.ALP_URL}appDetails/sku/{sku}"
            f"/version/{version}?SelectedTab=generalInformation"
        )
        app_page.goto(target, wait_until="domcontentloaded")

        # Wait (bounded) for the Basic Information to render.
        self._poll_until(
            app_page,
            lambda: app_page.get_by_text("App Title", exact=True).count() > 0,
        )

        # The top badge banner (Trophy / TOP_APP / TRUSTED ...) is in a
        # separate branch that renders a beat later. Wait for the page to
        # settle so badges are present before we read them. This is a
        # single short settle, not a per-app penalty.
        if self.GENERAL_INFO_NETWORKIDLE_MS > 0:
            try:
                app_page.wait_for_load_state(
                    "networkidle",
                    timeout=self.GENERAL_INFO_NETWORKIDLE_MS,
                )
            except Exception:
                pass
        if self.GENERAL_INFO_SETTLE_MS > 0:
            app_page.wait_for_timeout(self.GENERAL_INFO_SETTLE_MS)

        # Version status = final segment after the LAST " - " in the
        # version dropdown label (robust to earlier " - " / parentheses).
        version_status = ""
        trig = app_page.locator(self.VERSIONS_TRIGGER)
        if trig.count() > 0:
            label = trig.first.inner_text().strip()
            if " - " in label:
                version_status = label.rsplit(" - ", 1)[1].strip()

        alp_link = (
            f"{self.ALP_URL}appDetails/sku/{sku}"
            f"/version/{version}?SelectedTab=generalInformation"
        )

        return {
            "App_Title": self._text_field_value(app_page, "App Title"),
            "Live_ASIN": self._asin_field_value(app_page, "Live ASIN"),
            "Test_ASIN": self._asin_field_value(app_page, "Test ASIN"),
            # Numeric version so Excel stores it as a number, not text.
            "Match_Version": int(version),
            "Version_Status": version_status,
            "New_SHA256": "",  # filled by caller (NA / live SHA / NO_MALWARE)
            "App_Tags": self._collect_app_tags(app_page),
            "ALP_Link": alp_link,
        }

    def _collect_app_tags(self, app_page):
        """
        Collect the app-level badges (Trophy / TOP_APP / TRUSTED / ...)
        shown below the tab bar, keeping only those whose text contains
        one of APP_TAG_KEYWORDS (case-insensitive). Kept as shown (no
        dedupe), comma-joined. Returns 'NA' if none match.
        """
        try:
            # Badges render as spans with a hashed "awsui_badge_" class,
            # wrapped in <span class="warning">, in a top banner branch
            # that renders slightly after the Basic Information card.
            badges = app_page.locator('span[class*="awsui_badge"]')

            texts = []
            for i in range(badges.count()):
                t = badges.nth(i).inner_text().strip()
                if t:
                    texts.append(t)

            found = [
                t for t in texts
                if any(k in t.lower() for k in APP_TAG_KEYWORDS)
            ]
            if found:
                return ", ".join(found)
        except Exception:
            pass
        return "NA"

    # -----------------------------------------------------------------
    # Per-package orchestration
    # -----------------------------------------------------------------

    def process_package(self, package, expected_sha256):
        """
        Full ALP flow for one package: search -> open apps -> match ->
        collect. Returns (result_values_or_None, status_string).

        result_values is a dict keyed by ALP_RESULT_COLUMNS on a match;
        None otherwise (caller writes NO_MATCH).
        """
        # Recreate the main search page if it died.
        if self.page.is_closed():
            self.page = self.context.new_page()

        self.page.bring_to_front()
        self.search_package(package)

        # Guard: if the search returns more than MAX_RESULT_APPS apps,
        # skip the package entirely instead of opening them all. Use the
        # banner count (true total across pages); fall back to the number
        # of links on the page.
        banner_count = self.get_result_count()

        apps = self.collect_result_apps()
        self.log(f"  apps found: {len(apps)} (banner: {banner_count})")

        if not apps and not banner_count:
            values = {name: "MANUAL_CHECK" for name in ALP_RESULT_COLUMNS}
            return values, "NO APPS -> MANUAL_CHECK"

        effective_count = banner_count if banner_count is not None else len(apps)

        if effective_count > self.MAX_RESULT_APPS:
            values = {
                name: "MANUAL_CHECK" for name in ALP_RESULT_COLUMNS
            }
            return values, f"TOO MANY RESULTS ({effective_count} apps) -> MANUAL_CHECK"

        if not apps:
            values = {name: "MANUAL_CHECK" for name in ALP_RESULT_COLUMNS}
            return values, "NO APPS -> MANUAL_CHECK"

        opened_pages = self.open_result_apps(apps)

        # Track whether the malware panel was seen while processing THIS
        # package, to distinguish a genuine no-match from an access issue.
        self._malware_panel_seen = False

        try:
            for app_page in opened_pages:
                app_page.bring_to_front()
                match = self.find_matching_binary(app_page, expected_sha256)
                if match:
                    info = self.collect_general_info(
                        app_page, match["sku"], match["version"]
                    )
                    # Exact SHA match: no live fallback needed.
                    info["New_SHA256"] = "NA"
                    status = (
                        f"MATCH {match['sku']} "
                        f"v{match['version']}/{match['binary']} "
                        f"-> {info['App_Title']}"
                    )
                    return info, status

            # No SHA match. If we never even saw the Malware Detection
            # Results panel, this is almost certainly an access/login
            # problem rather than a real no-match -- flag it distinctly.
            if not self._malware_panel_seen:
                values = {
                    name: "MANUAL_CHECK" for name in ALP_RESULT_COLUMNS
                }
                return values, "NO MALWARE PANEL -> MANUAL_CHECK"

            # No SHA match: fall back to the LIVE version, if one exists.
            for app_page in opened_pages:
                app_page.bring_to_front()
                sku, _ = self._parse_sku_and_version(app_page.url)

                live_version = self.find_live_version(app_page)
                if live_version is None:
                    continue

                self.log(f"  Live fallback: version {live_version}")

                # Live binary SHA256 (across all live binaries).
                live_sha = self.get_live_binary_sha256(
                    app_page, sku, live_version
                )

                # Collect the 5 fields from the live version.
                info = self.collect_general_info(
                    app_page, sku, live_version
                )
                info["New_SHA256"] = live_sha

                status = (
                    f"LIVE FALLBACK {sku} v{live_version} "
                    f"-> {info['App_Title']} (New_SHA256={live_sha})"
                )
                return info, status

            # No SHA match and no LIVE version anywhere.
            values = {name: "MANUAL_CHECK" for name in ALP_RESULT_COLUMNS}
            return values, "NO MATCH -> MANUAL_CHECK"

        finally:
            # Always close app tabs before the next package, even on
            # error. Never close the main search page.
            for app_page in opened_pages:
                if app_page is self.page:
                    continue
                try:
                    app_page.close()
                except Exception:
                    pass
