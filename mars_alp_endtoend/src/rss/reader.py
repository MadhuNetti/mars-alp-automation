"""
Outlook reader for the "Amazon Detection and Bitmap Rss Daily Report"
emails (COM via pywin32).

Connects to the running Outlook desktop app, scans the Inbox for the
RSS daily-report emails whose REPORT DATE (in the subject, e.g.
"... Daily Report (2026-08-14)") falls in a given month/year, and
yields each email's subject, report date, and HTML body.

The report body is an HTML table, so we return the HTMLBody (the parser
reads the table cells from it). No emails are modified -- read only.
"""

import re

import win32com.client
import pythoncom

# Outlook default folder id for the Inbox.
_OL_FOLDER_INBOX = 6

# These emails are titled "Amazon Detection and Bitmap Rss Daily Report".
# Matched loosely (case-insensitive) so minor wording/forward prefixes
# ("FW:") still match.
_SUBJECT_HINTS = ("amazon detection and bitmap", "rss daily report")

# Report date embedded in the subject, e.g. "(2026-08-14)".
_SUBJECT_DATE_RE = re.compile(r"(\d{4})-(\d{2})-(\d{2})")


class RssOutlookReader:

    def __init__(self, verbose=False):
        self.verbose = verbose
        self.outlook = None
        self.namespace = None

    def log(self, *args):
        if self.verbose:
            print(*args)

    def connect(self):
        """Attach to the running Outlook session."""
        pythoncom.CoInitialize()
        self.outlook = win32com.client.Dispatch("Outlook.Application")
        self.namespace = self.outlook.GetNamespace("MAPI")

    def _inbox(self):
        return self.namespace.GetDefaultFolder(_OL_FOLDER_INBOX)

    @staticmethod
    def _looks_like_rss_email(subject):
        s = (subject or "").lower()
        return any(h in s for h in _SUBJECT_HINTS)

    @staticmethod
    def report_date_from_subject(subject):
        """
        Extract the report date (date only) from the subject, e.g.
        'Amazon ... Daily Report (2026-08-14)' -> '2026-08-14'.
        Returns (yyyy, mm, dd) ints or None.
        """
        m = _SUBJECT_DATE_RE.search(subject or "")
        if not m:
            return None
        return int(m.group(1)), int(m.group(2)), int(m.group(3))

    def iter_rss_emails(self, year, month):
        """
        Yield {subject, report_date, html} for Inbox RSS report emails
        whose REPORT DATE (from the subject) is in the given year/month.

        We first narrow by ReceivedTime for speed (widened by a few days
        on each side, since a daily report may arrive a day after its
        report date), then filter precisely on the subject's report date.
        """
        inbox = self._inbox()
        items = inbox.Items
        items.Sort("[ReceivedTime]", True)  # newest first

        # ReceivedTime window: the month, widened by ~3 days each side so
        # a report dated late in the month but delivered early next month
        # (or vice versa) is still scanned. Precise month filtering is
        # done below using the subject's report date.
        start_m, start_y = month, year
        # previous month for the lower pad
        if month == 1:
            lo_m, lo_y = 12, year - 1
        else:
            lo_m, lo_y = month - 1, year
        # next month for the upper bound
        if month == 12:
            hi_m, hi_y = 1, year + 1
        else:
            hi_m, hi_y = month + 1, year

        # Restrict from ~end of previous month to ~start of month after.
        start = f"{lo_m:02d}/25/{lo_y}"
        end = f"{hi_m:02d}/05/{hi_y}"
        restriction = (
            f"[ReceivedTime] >= '{start} 12:00 AM' AND "
            f"[ReceivedTime] < '{end} 11:59 PM'"
        )
        try:
            items = items.Restrict(restriction)
        except Exception as exc:
            self.log(f"  [reader] Restrict failed ({exc}); scanning all.")

        matched = 0
        for item in items:
            # Only MailItem objects (class 43) have Subject/HTMLBody.
            try:
                if item.Class != 43:
                    continue
            except Exception:
                continue

            try:
                subject = item.Subject or ""
                if not self._looks_like_rss_email(subject):
                    continue

                rd = self.report_date_from_subject(subject)
                if rd is None:
                    # No report date in subject -> can't place it in a
                    # month reliably; skip.
                    continue
                y, m, _d = rd
                if not (y == year and m == month):
                    continue

                html = ""
                try:
                    html = item.HTMLBody or ""
                except Exception:
                    html = ""
                # Fallback to plain text if HTML is empty.
                if not html:
                    try:
                        html = item.Body or ""
                    except Exception:
                        html = ""

                matched += 1
                yield {
                    "subject": subject,
                    "report_date": f"{rd[0]:04d}-{rd[1]:02d}-{rd[2]:02d}",
                    "html": html,
                }
            except Exception as exc:
                self.log(f"  [reader] skipped an item: {exc}")
                continue

        self.log(f"  [reader] matched {matched} RSS report email(s).")

    def close(self):
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass
