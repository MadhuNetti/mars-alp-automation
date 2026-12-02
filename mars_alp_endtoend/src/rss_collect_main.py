"""
Amazon Detection & Bitmap RSS Daily Report collector.

Scans the Outlook Inbox for the daily "Amazon Detection and Bitmap Rss
Daily Report" emails whose REPORT DATE (in the subject) falls in a given
month + year, parses each Detection change row, and writes them to an
Excel sheet.

The output has a 'sha256' column, so it feeds straight into the
MARS -> ALP end-to-end run (run.bat).

Usage:
    python src/rss_collect_main.py                 # prompts for month+year
    python src/rss_collect_main.py August 2026
    python src/rss_collect_main.py 8 2026
"""

import sys
import time
from datetime import datetime

from rss.reader import RssOutlookReader
from rss.parser import parse_detection_rows
from rss.excel import write_results


_MONTHS = {
    "january": 1, "february": 2, "march": 3, "april": 4, "may": 5,
    "june": 6, "july": 7, "august": 8, "september": 9, "october": 10,
    "november": 11, "december": 12,
    "jan": 1, "feb": 2, "mar": 3, "apr": 4, "jun": 6, "jul": 7,
    "aug": 8, "sep": 9, "sept": 9, "oct": 10, "nov": 11, "dec": 12,
}


def _fmt_secs(seconds):
    seconds = int(seconds)
    m, s = divmod(seconds, 60)
    return f"{m}m {s}s" if m else f"{s}s"


def _parse_month(text):
    text = (text or "").strip().lower()
    if text in _MONTHS:
        return _MONTHS[text]
    if text.isdigit() and 1 <= int(text) <= 12:
        return int(text)
    return None


def _get_month_year(argv):
    month = year = None
    if len(argv) >= 2:
        month = _parse_month(argv[0])
        y = argv[1].strip()
        year = int(y) if y.isdigit() else None

    while month is None:
        month = _parse_month(input("Enter month (e.g. August or 8): "))
        if month is None:
            print("  Please enter a valid month name or number 1-12.")

    while year is None:
        y = input("Enter year (e.g. 2026): ").strip()
        if y.isdigit() and 2000 <= int(y) <= 2100:
            year = int(y)
        else:
            print("  Please enter a valid 4-digit year.")

    return month, year


def run(month, year):
    month_name = datetime(year, month, 1).strftime("%B")
    print("=" * 70)
    print(f"AMAZON RSS DAILY REPORT - {month_name} {year}")
    print("=" * 70)

    reader = RssOutlookReader(verbose=True)
    all_rows = []
    seen_sha = set()
    emails_scanned = 0
    emails_with_rows = 0
    duplicates_skipped = 0
    elapsed = 0.0

    try:
        reader.connect()
        print("Connected to Outlook. Scanning Inbox...")
        start = time.monotonic()
        last_beat = start

        for mail in reader.iter_rss_emails(year, month):
            emails_scanned += 1

            now = time.monotonic()
            if now - last_beat >= 5:
                print(f"  ... scanned {emails_scanned} report(s), "
                      f"{len(all_rows)} detections so far "
                      f"({_fmt_secs(now - start)})")
                last_beat = now

            rows = parse_detection_rows(mail["html"])
            if not rows:
                continue
            emails_with_rows += 1

            for r in rows:
                # Prefer the row's own date; fall back to the subject's
                # report date if the cell had none.
                if not r.get("date"):
                    r["date"] = mail["report_date"]

                # De-dupe by SHA256, keeping the FIRST seen (emails are
                # iterated newest-first, so that is the most recent).
                sha = r["sha256"]
                if sha in seen_sha:
                    duplicates_skipped += 1
                    continue
                seen_sha.add(sha)
                all_rows.append(r)

        elapsed = time.monotonic() - start
    finally:
        reader.close()

    out_name = f"Amazon_RSS_{month_name}_{year}.xlsx"
    written = write_results(all_rows, out_name)

    print()
    print("=" * 70)
    print("AMAZON RSS COLLECTION COMPLETE")
    print("=" * 70)
    print(f"  Reports scanned        : {emails_scanned}")
    print(f"  Reports with detections: {emails_with_rows}")
    print(f"  Duplicate SHA256 skipped: {duplicates_skipped}")
    print(f"  Unique detections written: {written}")
    print(f"  Output file            : {out_name}")
    print(f"  Time taken             : {_fmt_secs(elapsed)}")
    print("=" * 70)
    print()
    print("Next: feed this file into the MARS -> ALP run:")
    print(f'    run.bat "{out_name}"')
    print("=" * 70)


def main():
    args = sys.argv[1:]
    month, year = _get_month_year(args)
    run(month, year)


if __name__ == "__main__":
    main()
