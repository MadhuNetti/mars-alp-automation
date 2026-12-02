"""
Trend Micro (TrendAI) email-results collector.

Scans the Outlook Inbox for TrendAI analysis-result emails received in a
given month + year, parses each analysed sample (SAFE / MALICIOUS with
taxonomy), and writes them to an Excel sheet.

Usage:
    python src/trendmicro_main.py                 # prompts for month+year
    python src/trendmicro_main.py September 2026
    python src/trendmicro_main.py 9 2026
"""

import sys
import time
from datetime import datetime


def _fmt_secs(seconds):
    seconds = int(seconds)
    m, s = divmod(seconds, 60)
    return f"{m}m {s}s" if m else f"{s}s"

from email_tasks.services.outlook_reader import OutlookReader
from email_tasks.services.trend_parser import (
    parse_subject_ids, parse_binary_type, parse_samples,
    body_sha1s_with_lines,
)
from email_tasks.services.results_excel import write_results


_MONTHS = {
    "january": 1, "february": 2, "march": 3, "april": 4, "may": 5,
    "june": 6, "july": 7, "august": 8, "september": 9, "october": 10,
    "november": 11, "december": 12,
    "jan": 1, "feb": 2, "mar": 3, "apr": 4, "jun": 6, "jul": 7,
    "aug": 8, "sep": 9, "sept": 9, "oct": 10, "nov": 11, "dec": 12,
}


def _parse_month(text):
    """Accept a month name or number (1-12). Returns int or None."""
    text = (text or "").strip().lower()
    if text in _MONTHS:
        return _MONTHS[text]
    if text.isdigit() and 1 <= int(text) <= 12:
        return int(text)
    return None


def _get_month_year(argv):
    """Resolve month+year from args or by prompting. Both mandatory."""
    month = year = None
    if len(argv) >= 2:
        month = _parse_month(argv[0])
        y = argv[1].strip()
        year = int(y) if y.isdigit() else None

    while month is None:
        month = _parse_month(input("Enter month (e.g. September or 9): "))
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
    print(f"TREND MICRO EMAIL RESULTS - {month_name} {year}")
    print("=" * 70)

    reader = OutlookReader(verbose=True)
    all_rows = []
    seen_sha1 = set()
    emails_scanned = 0
    emails_with_results = 0
    skipped_no_tm = 0
    duplicates_skipped = 0

    try:
        reader.connect()
        print("Connected to Outlook. Scanning Inbox...")
        start = time.monotonic()
        last_beat = start
        elapsed = 0.0

        for mail in reader.iter_trend_emails(year, month):
            emails_scanned += 1

            # Heartbeat: reassure the user it's alive during long scans.
            now = time.monotonic()
            if now - last_beat >= 5:
                print(f"  ... scanned {emails_scanned} emails, "
                      f"{len(all_rows)} samples so far "
                      f"({_fmt_secs(now - start)})")
                last_beat = now

            # Authoritative test: did we actually parse any sample rows?
            # (Marker phrases vary across templates, so we rely on the
            # parser finding real '<name/sha1> - verdict' lines.)
            samples = parse_samples(mail["body"])
            if not samples:
                continue

            tm_id, sim_id = parse_subject_ids(mail["subject"])
            # Only keep results tied to a real TM reach-out id in the
            # subject -- without it, it is not a TrendAI reach-out reply
            # we can act on (e.g. daily status reports).
            if not tm_id:
                skipped_no_tm += 1
                continue

            emails_with_results += 1
            sim_id = sim_id or "NA"
            binary = parse_binary_type(mail["subject"])
            received = mail["received"]
            date_str = ""
            if received is not None:
                try:
                    date_str = received.strftime("%Y-%m-%d")
                except Exception:
                    date_str = str(received)

            for s in samples:
                # De-dupe by SHA1, keeping the LATEST result. Emails are
                # iterated newest-first, so the first time we see a SHA1
                # is its most recent result; skip older duplicates.
                if s["sha1"] in seen_sha1:
                    duplicates_skipped += 1
                    continue
                seen_sha1.add(s["sha1"])
                s["date"] = date_str
                s["binary"] = binary
                s["tm_reachout_id"] = tm_id
                s["sim_id"] = sim_id
                all_rows.append(s)
        elapsed = time.monotonic() - start
    finally:
        reader.close()

    safe = sum(1 for r in all_rows if r["safe"] == "Yes")
    mal = sum(1 for r in all_rows if r["malicious"] == "Yes")

    out_name = f"TrendMicro_Results_{month_name}_{year}.xlsx"
    written = write_results(all_rows, out_name)

    print()
    print("=" * 70)
    print("TREND MICRO COLLECTION COMPLETE")
    print("=" * 70)
    print(f"  Emails scanned (Trend-like) : {emails_scanned}")
    print(f"  Emails with results         : {emails_with_results}")
    print(f"  Skipped (no TM reach-out id): {skipped_no_tm}")
    print(f"  Duplicate SHA1 skipped      : {duplicates_skipped}")
    print(f"  Unique samples written      : {written}")
    print(f"    Safe                      : {safe}")
    print(f"    Malicious                 : {mal}")
    print(f"  Output file                 : {out_name}")
    print(f"  Time taken                  : {_fmt_secs(elapsed)}")
    print("=" * 70)


def audit(month, year):
    """
    Reconciliation check: for every Trend email in the month, compare the
    SHA1s the PARSER captured against EVERY 40-hex SHA1 present in the
    body. Any SHA1 in the body that the parser missed is reported (with
    the full line it sits on) so unhandled formats surface automatically.

    Writes 'TrendMicro_Audit_<Month>_<Year>.txt'.
    """
    month_name = datetime(year, month, 1).strftime("%B")
    print("=" * 70)
    print(f"TREND MICRO AUDIT - {month_name} {year}")
    print("=" * 70)

    reader = OutlookReader(verbose=False)
    out_name = f"TrendMicro_Audit_{month_name}_{year}.txt"

    scanned = 0
    with_missed = 0
    total_missed = 0

    try:
        reader.connect()
        print("Connected to Outlook. Auditing Inbox...")
        start = time.monotonic()
        last_beat = start
        audit_elapsed = 0.0
        with open(out_name, "w", encoding="utf-8") as fh:
            fh.write(f"TREND MICRO AUDIT - {month_name} {year}\n")
            fh.write("Emails where the parser missed a body SHA1.\n")
            fh.write("=" * 70 + "\n")

            for mail in reader.iter_trend_emails(year, month):
                scanned += 1
                now = time.monotonic()
                if now - last_beat >= 5:
                    print(f"  ... audited {scanned} emails, "
                          f"{with_missed} with misses "
                          f"({_fmt_secs(now - start)})")
                    last_beat = now
                body = mail["body"]
                captured = {s["sha1"] for s in parse_samples(body)}
                body_map = body_sha1s_with_lines(body)
                missed = {
                    s: line for s, line in body_map.items()
                    if s not in captured
                }
                if not missed:
                    continue
                with_missed += 1
                total_missed += len(missed)
                tm_id, _ = parse_subject_ids(mail["subject"])
                fh.write("\n" + "-" * 70 + "\n")
                fh.write(f"Subject: {mail['subject']}\n")
                fh.write(f"TM id  : {tm_id or 'NA'}\n")
                fh.write(f"captured={len(captured)} "
                         f"body_sha1={len(body_map)} "
                         f"missed={len(missed)}\n")
                for s, line in missed.items():
                    fh.write(f"  MISSED {s}  |  line: {line[:100]}\n")
        audit_elapsed = time.monotonic() - start
    finally:
        reader.close()

    print()
    print("=" * 70)
    print("AUDIT COMPLETE")
    print("=" * 70)
    print(f"  Emails scanned            : {scanned}")
    print(f"  Emails with missed SHA1s  : {with_missed}")
    print(f"  Total missed SHA1s        : {total_missed}")
    print(f"  Report                    : {out_name}")
    print(f"  Time taken                : {_fmt_secs(audit_elapsed)}")
    print("=" * 70)
    if with_missed == 0:
        print("  No missed SHA1s -- parser captured everything.")


def main():
    args = sys.argv[1:]
    is_audit = "--audit" in args
    args = [a for a in args if a != "--audit"]
    month, year = _get_month_year(args)
    if is_audit:
        audit(month, year)
    else:
        run(month, year)


if __name__ == "__main__":
    main()
