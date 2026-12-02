"""
Outlook reader (COM via pywin32).

Connects to the running Outlook desktop app, scans the Inbox for the
Trend Micro (TrendAI) result emails received within a given month/year,
and yields their subject, received date, and plain-text body.

No emails are modified -- read only.
"""

import win32com.client
import pythoncom

# Outlook default folder id for the Inbox.
_OL_FOLDER_INBOX = 6

# We only care about mails from Trend Micro's support address / name,
# with a TrendAI subject. Kept loose so minor wording changes still match.
_SENDER_HINTS = ("trend micro", "trendmicro", "trendai")
_SUBJECT_HINTS = ("trendai", "support request")


class OutlookReader:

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
    def _looks_like_trend_email(subject, sender):
        subject_l = (subject or "").lower()
        sender_l = (sender or "").lower()
        sender_ok = any(h in sender_l for h in _SENDER_HINTS)
        subject_ok = any(h in subject_l for h in _SUBJECT_HINTS)
        # Accept if either the sender or the subject clearly matches.
        return sender_ok or subject_ok

    def iter_trend_emails(self, year, month):
        """
        Yield {subject, received (datetime), body} for Inbox emails that
        look like Trend Micro result emails and were received in the
        given year/month.

        Uses Outlook's Restrict on ReceivedTime for speed, then filters
        by sender/subject in Python.
        """
        inbox = self._inbox()
        items = inbox.Items
        items.Sort("[ReceivedTime]", True)  # newest first

        # Build an Outlook DASL/date restriction for the month window.
        start = f"{month:02d}/01/{year}"
        # First day of next month.
        if month == 12:
            end = f"01/01/{year + 1}"
        else:
            end = f"{month + 1:02d}/01/{year}"

        restriction = (
            f"[ReceivedTime] >= '{start} 12:00 AM' AND "
            f"[ReceivedTime] < '{end} 12:00 AM'"
        )
        try:
            items = items.Restrict(restriction)
        except Exception as exc:
            self.log(f"  [reader] Restrict failed ({exc}); scanning all.")

        count = 0
        for item in items:
            # Only MailItem objects (class 43) have Subject/Body/Sender.
            try:
                if item.Class != 43:
                    continue
            except Exception:
                continue

            try:
                subject = item.Subject or ""
                sender = ""
                try:
                    sender = item.SenderName or ""
                except Exception:
                    pass
                try:
                    if not sender:
                        sender = item.SenderEmailAddress or ""
                except Exception:
                    pass

                if not self._looks_like_trend_email(subject, sender):
                    continue

                received = None
                try:
                    # pywintypes datetime -> native datetime.
                    received = item.ReceivedTime
                except Exception:
                    pass

                body = item.Body or ""
                count += 1
                yield {
                    "subject": subject,
                    "received": received,
                    "body": body,
                }
            except Exception as exc:
                self.log(f"  [reader] skipped an item: {exc}")
                continue

        self.log(f"  [reader] matched {count} Trend-like emails.")

    def close(self):
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass
