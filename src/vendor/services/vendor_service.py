"""
Vendor email collection service.

For a vendor code, navigate DIRECTLY to the ALP vendor-details URL
(no search needed) and collect:

    vendor_name   - the page <h1> heading (minus the status badge)
    vendor_email  - Contact Information -> E-mail (General Information)
    userlist      - all emails from the User List tab (comma-joined)

Two tabs are read via direct URLs:
    .../vendorDetails/code/<CODE>?SelectedTab=generalInformation
    .../vendorDetails/code/<CODE>?SelectedTab=userList

Reuses AlpService for the persistent Chrome session + manual login.
"""

from alp.services.alp_service import AlpService


NOT_FOUND = "NOT_FOUND"


class VendorService(AlpService):

    def _vendor_url(self, code, tab):
        return (f"{self.ALP_URL}vendorDetails/code/{code}"
                f"?SelectedTab={tab}")

    # ------------------------------------------------------------------
    # Readers (page.evaluate based -> robust to hashed CSS classes)
    # ------------------------------------------------------------------

    def _read_vendor_name(self, page):
        """
        The vendor name is the <h1> heading text with the trailing status
        badge removed, e.g. 'KIDS GAMES LLCREADY' -> 'KIDS GAMES LLC'.

        The status badge is a child of the h1 (not a clean sibling span),
        so span-walking is unreliable. Instead we take the full h1 text
        and strip a trailing status word (with or without a leading space).
        """
        try:
            return page.evaluate(
                r"""
                () => {
                  const h1 = document.querySelector('h1');
                  if (!h1) return '';
                  let t = (h1.textContent || '').trim();
                  // Remove a trailing status badge word, optionally
                  // preceded by whitespace, e.g. 'Name READY' or
                  // 'NameREADY'.
                  t = t.replace(
                    /\s*(READY|DISABLED|PENDING|SIDELINED|SUSPENDED|ACTIVE|INACTIVE|BLOCKED|REJECTED|APPROVED)\s*$/i,
                    '');
                  return t.trim();
                }
                """
            ) or ""
        except Exception:
            return ""

    def _read_contact_email(self, page):
        """
        Contact Information -> field whose label is exactly 'E-mail'.
        The value is rendered inside a link-button span (the awsui
        'variant-link' button) sitting after the label, NOT as plain text
        in the label's own group -- so the old label-group innerText scan
        matched nothing.

        Strategy:
          1. Find the 'E-mail' label element.
          2. From the field group that contains it, read the link-button
             span text (button.awsui_variant-link span, or any <a>/<button>)
             and extract an email.
          3. Fallback: scan every link-button span on the page for the
             one email that is NOT a user-list style row (there is only
             one Contact E-mail), preferring one near an 'E-mail' label.
        """
        try:
            return page.evaluate(
                r"""
                () => {
                  // Match a value that is JUST an email (the whole trimmed
                  // text), so we don't grab unrelated strings that merely
                  // contain an '@'.
                  const EXACT = /^[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}$/;
                  const FIND  = /[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}/;

                  const asEmail = (el) => {
                    if (!el) return '';
                    const t = (el.innerText || el.textContent || '').trim();
                    if (EXACT.test(t)) return t;
                    const m = t.match(FIND);
                    return m ? m[0] : '';
                  };

                  // The value is rendered as the text of a link-styled
                  // <button type="submit"> (hashed awsui classes we must
                  // NOT rely on). Collect every button whose visible text
                  // is exactly an email -- these are the clickable
                  // email/phone fields on the General Information card.
                  const emailButtons = [...document.querySelectorAll('button')]
                    .filter(b => EXACT.test(
                      (b.innerText || b.textContent || '').trim()));

                  // 1) Anchor to the exact 'E-mail' label: pick the email
                  //    button that is DOM-closest to a label reading
                  //    'E-mail' (handles cards that also show a 'Phone' or
                  //    other link-button field).
                  const labels = [...document.querySelectorAll('*')]
                    .filter(d => (d.textContent || '').trim() === 'E-mail'
                              && d.children.length === 0);

                  if (labels.length && emailButtons.length) {
                    // Walk up from the label to find the field group that
                    // also contains an email button.
                    for (const lab of labels) {
                      let group = lab;
                      for (let up = 0; up < 5 && group; up++) {
                        const btn = [...group.querySelectorAll('button')]
                          .find(b => EXACT.test(
                            (b.innerText || b.textContent || '').trim()));
                        if (btn) return asEmail(btn);
                        group = group.parentElement;
                      }
                    }
                  }

                  // 2) A mailto link, if present.
                  const mailto = document.querySelector('a[href^="mailto:"]');
                  if (mailto) {
                    const href = (mailto.getAttribute('href') || '')
                      .replace(/^mailto:/i, '').trim();
                    if (EXACT.test(href)) return href;
                    const e = asEmail(mailto);
                    if (e) return e;
                  }

                  // 3) Fallback: the single email-valued button on the card.
                  if (emailButtons.length === 1) return asEmail(emailButtons[0]);
                  if (emailButtons.length > 1) {
                    // More than one email button (e.g. E-mail + another):
                    // prefer the first, since Contact Information lists
                    // E-mail before any secondary address.
                    return asEmail(emailButtons[0]);
                  }

                  return '';
                }
                """
            ) or ""
        except Exception:
            return ""

    def _read_userlist_emails(self, page):
        """
        User List tab: each table row's EMAIL is the 2nd <td>. Return a
        comma-joined, de-duplicated list of all emails (order preserved).
        """
        try:
            emails = page.evaluate(
                r"""
                () => {
                  const out = [];
                  const trs = [...document.querySelectorAll(
                      'table tbody tr')];
                  for (const tr of trs) {
                    const tds = [...tr.querySelectorAll('td')];
                    if (tds.length < 2) continue;
                    const txt = (tds[1].innerText || '').trim();
                    const m = txt.match(
                      /[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}/);
                    if (m) out.push(m[0]);
                  }
                  return out;
                }
                """
            ) or []
            seen = []
            for e in emails:
                if e and e not in seen:
                    seen.append(e)
            return ", ".join(seen)
        except Exception:
            return ""

    def _vendor_page_ready(self, page):
        """True once the vendor General Information page has rendered
        (an h1 heading with real text, or a 'Vendor Code' label)."""
        try:
            return page.evaluate(
                r"""
                () => {
                  const h1 = document.querySelector('h1');
                  const hasName = h1 && (h1.textContent || '').trim().length > 0;
                  const hasVendorCode = [...document.querySelectorAll('div')]
                    .some(d => (d.textContent || '').trim() === 'Vendor Code');
                  return !!(hasName || hasVendorCode);
                }
                """
            )
        except Exception:
            return False

    def _vendor_not_found(self, page):
        """True if the page shows a not-found / error state for the code."""
        try:
            return page.evaluate(
                r"""
                () => /vendor\s+not\s+found|no\s+vendor|does\s+not\s+exist|
                       could\s+not\s+be\s+found/ix
                    .test(document.body.innerText || '')
                """
            )
        except Exception:
            return False

    def _contact_section_ready(self, page):
        """
        True once the Contact Information section has rendered far enough
        to read the E-mail. We consider it ready when EITHER:
          - the 'E-mail' label is present AND a button whose visible text
            is exactly an email exists (value rendered), OR
          - the 'E-mail' label is present but there is clearly no value
            (so we don't wait the whole timeout on vendors with a blank
            contact email).
        The label itself renders a beat before the clickable value button,
        so polling on the value is what makes the read reliable.
        """
        try:
            return page.evaluate(
                r"""
                () => {
                  const EXACT = /^[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}$/;
                  const hasEmailBtn = [...document.querySelectorAll('button')]
                    .some(b => EXACT.test(
                      (b.innerText || b.textContent || '').trim()));
                  if (hasEmailBtn) return true;
                  // label present but value not an email button -> treat
                  // the section as settled (blank/non-standard contact).
                  const hasLabel = [...document.querySelectorAll('*')]
                    .some(d => (d.textContent || '').trim() === 'E-mail'
                            && d.children.length === 0);
                  return hasLabel;
                }
                """
            )
        except Exception:
            return False

    def _userlist_ready(self, page):
        """True once the User List table has rendered rows OR an empty
        state (so we don't wait the full timeout on vendors with no
        users)."""
        try:
            return page.evaluate(
                r"""
                () => {
                  const trs = document.querySelectorAll('table tbody tr');
                  if (trs.length > 0) return true;
                  // empty-state text or the table header rendered
                  const b = document.body.innerText || '';
                  return /no\s+users|no\s+records|no\s+data/i.test(b)
                    || /\bEmail\b/.test(b);
                }
                """
            )
        except Exception:
            return False

    # ------------------------------------------------------------------
    # Navigation helper
    # ------------------------------------------------------------------

    def _goto(self, page, url, retries=2):
        """
        page.goto that tolerates the transient 'interrupted by another
        navigation' error (happens on the very first vendor while the
        browser is still settling on the ALP home page).
        """
        last_err = None
        for attempt in range(retries + 1):
            try:
                page.goto(url, wait_until="domcontentloaded")
                return
            except Exception as err:  # pragma: no cover - timing dependent
                msg = str(err)
                last_err = err
                if "interrupted by another navigation" in msg \
                        or "navigation" in msg.lower():
                    page.wait_for_timeout(800)
                    continue
                raise
        if last_err:
            # final attempt without swallowing
            page.goto(url, wait_until="domcontentloaded")

    # ------------------------------------------------------------------
    # Per-vendor orchestration
    # ------------------------------------------------------------------

    def collect_vendor(self, code):
        """
        Collect (vendor_name, vendor_email, userlist) for a vendor code.
        Returns a dict keyed by the result columns.
        """
        from vendor.excel_vendor import MANUAL_CHECK

        link = f"{self.ALP_URL}vendorDetails/code/{code}"

        if self.page.is_closed():
            self.page = self.context.new_page()
        page = self.page

        # --- General Information tab ---
        self._goto(page, self._vendor_url(code, "generalInformation"))
        ready = self._poll_until(
            page,
            lambda: self._vendor_page_ready(page) or self._vendor_not_found(page),
        )

        if not ready:
            return {
                "vendor_code": code, "vendor_link": link,
                "vendor_name": MANUAL_CHECK, "vendor_email": MANUAL_CHECK,
                "userlist": MANUAL_CHECK,
            }

        if self._vendor_not_found(page):
            self.log(f"  {code}: vendor not found.")
            return {
                "vendor_code": code, "vendor_link": link,
                "vendor_name": NOT_FOUND, "vendor_email": NOT_FOUND,
                "userlist": NOT_FOUND,
            }

        # Poll until the Contact Information section (incl. the clickable
        # E-mail value) has rendered -- the value button appears a beat
        # after the page is "ready", which is why a fixed short sleep was
        # missing it. Bounded, so vendors with a blank email don't stall.
        self._poll_until(page, lambda: self._contact_section_ready(page))
        name = self._read_vendor_name(page)
        email = self._read_contact_email(page)
        # The value button can still land microseconds late; retry a few
        # times before giving up on the email.
        if not email:
            for _ in range(6):
                page.wait_for_timeout(250)
                email = self._read_contact_email(page)
                if email:
                    break

        # --- User List tab ---
        self._goto(page, self._vendor_url(code, "userList"))
        self._poll_until(page, lambda: self._userlist_ready(page))
        page.wait_for_timeout(300)
        userlist = self._read_userlist_emails(page)
        # name sometimes only read cleanly here; backfill if missing
        if not name:
            name = self._read_vendor_name(page)

        self.log(f"  {code}: name={name!r} email={email!r} "
                 f"users={userlist!r}")

        return {
            "vendor_code": code,
            "vendor_link": link,
            "vendor_name": name or NOT_FOUND,
            "vendor_email": email or "NA",
            "userlist": userlist or "NA",
        }
