"""
AROS Details Collection entry point.

For each row (date + asin + assetid), searches ALP by ASIN, then descends
the app's versions using the SECURITY certification workflow START date
vs the row's date (+/- 2 days). For each in-range version it checks the
Manual Activities SECURITY_GROUP results first, then the Automated
Activities SECURITY results, for the row's assetid. Versions with no
workflows fall back to the Binary Files tab (stopping after 3 consecutive
no-workflow versions). On a match it records where the assetid was found
(Manual / Automated / Binary Tab), the workflow start date, the asset
SHA1/SHA256, and the app's General Information.

Usage:
    python src/aros_details_main.py "WEEK37_DATA.xlsx"
    python src/aros_details_main.py "input.xlsx" "output.xlsx" [--log]
"""

import sys
import time
from datetime import datetime
from pathlib import Path

from aros.services.aros_service import AROSService
from aros.excel_aros import ArosExcel, RESULT_COLUMNS, MANUAL_CHECK


LIMIT = None  # process only first N rows (testing); None = all


def format_duration(seconds):
    seconds = int(seconds)
    h, rem = divmod(seconds, 3600)
    m, s = divmod(rem, 60)
    parts = []
    if h:
        parts.append(f"{h}h")
    if m or h:
        parts.append(f"{m}m")
    parts.append(f"{s}s")
    return " ".join(parts)


def _is_real_sha1(text):
    t = str(text or "").strip().lower()
    return len(t) == 40 and all(c in "0123456789abcdef" for c in t)


def run_aros(input_file, output_file, limit=LIMIT, log=False):
    excel = ArosExcel(input_file)
    records = excel.load()
    if limit is not None:
        records = records[:limit]

    total = len(records)
    print("=" * 70)
    print(f"AROS DETAILS COLLECTION - {total} rows")
    print(f"Input : {input_file}")
    print(f"Output: {output_file}")
    print("=" * 70)

    tally = {"matched": 0, "manual_check": 0, "errors": 0, "skipped": 0}
    results = []

    if total == 0:
        print("No rows found.")
        return tally

    log_handle = None
    if log:
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        log_path = str(Path(output_file).with_name(
            f"{Path(output_file).stem}_{stamp}.log"
        ))
        log_handle = open(log_path, "w", encoding="utf-8")
        print(f"Detailed log: {log_path}")

    svc = AROSService()
    if log_handle is not None:
        svc.log_file = log_handle

    def save():
        ArosExcel.write_results(results, output_file)

    try:
        svc.start()
        batch_start = time.monotonic()

        for i, rec in enumerate(records, start=1):
            asin = rec["asin"]
            assetid = rec["assetid"]
            row_date = rec["date"]
            package = rec.get("package", "")
            prefix = f"[{i}/{total}] {asin} asset={assetid}"
            svc.log("")
            svc.log("=" * 60)
            svc.log(f"{prefix}  date={row_date}")

            # No ASIN: still runnable if the row carries a package name
            # (process_row then searches ALP by package instead).
            if not asin and not package:
                print(f"{prefix} -> SKIP (no ASIN, no package)")
                tally["skipped"] += 1
                continue

            # Resume: keep rows already resolved (real 40-hex Asset_SHA1).
            prev = rec.get("existing_sha1", "")
            if _is_real_sha1(prev):
                print(f"{prefix} -> SKIP (already resolved)")
                tally["skipped"] += 1
                preserved = dict(rec.get("existing_row", {}))
                preserved.setdefault("date", row_date)
                preserved.setdefault("asin", asin)
                preserved.setdefault("assetid", assetid)
                results.append(preserved)
                continue

            if row_date is None:
                # No date -> can't bound the workflow window reliably.
                base = {c: MANUAL_CHECK for c in RESULT_COLUMNS}
                base["asin"] = asin
                base["assetid"] = assetid
                base["date"] = ""
                results.append(base)
                tally["manual_check"] += 1
                print(f"{prefix} -> NO DATE -> MANUAL_CHECK")
                save()
                continue

            try:
                values, status = svc.process_row(asin, assetid, row_date, package)
                results.append(values)
                if status.startswith("MATCH"):
                    tally["matched"] += 1
                else:
                    tally["manual_check"] += 1
                svc.log(f"  RESULT: {status}")
                print(f"{prefix} -> {status}")
                save()  # crash-safe per-row save

            except Exception as exc:
                # Browser/tab gone (window closed, Chrome crashed after a
                # network drop): every later row would fail instantly and be
                # wrongly marked MANUAL_CHECK. Stop instead, keeping what's
                # done, so the remaining rows can be resumed properly.
                if "has been closed" in str(exc):
                    svc.log(f"  RESULT: STOPPED (browser closed): {exc}")
                    print(f"{prefix} -> browser was closed; stopping run.")
                    print("  Results so far are saved. Ask for a resume "
                          "file to continue from here.")
                    tally["errors"] += 1
                    break
                svc.log(f"  RESULT: ERROR: {exc}")
                print(f"{prefix} -> ERROR: {exc}")
                base = {c: MANUAL_CHECK for c in RESULT_COLUMNS}
                base["asin"] = asin
                base["assetid"] = assetid
                base["date"] = row_date
                results.append(base)
                tally["errors"] += 1
                save()

        save()
        elapsed = time.monotonic() - batch_start

        print()
        print("=" * 70)
        print("AROS DETAILS COLLECTION COMPLETE")
        print("=" * 70)
        print(f"  Rows        : {total}")
        print(f"  Matched     : {tally['matched']}")
        print(f"  Manual check: {tally['manual_check']}")
        print(f"  Errors      : {tally['errors']}")
        print(f"  Skipped     : {tally['skipped']}")
        print(f"  Time taken  : {format_duration(elapsed)}")
        print(f"  Output      : {output_file}")
        print("=" * 70)

    finally:
        try:
            save()
        except Exception:
            pass
        svc.close()
        if log_handle is not None:
            try:
                log_handle.close()
            except Exception:
                pass

    return tally


def main():
    args = sys.argv[1:]
    want_log = "--log" in args
    args = [a for a in args if a != "--log"]

    # Optional --limit N (test on the first N rows). May appear anywhere.
    limit = LIMIT
    cleaned = []
    i = 0
    while i < len(args):
        a = args[i]
        if a in ("--limit", "-n") and i + 1 < len(args) and args[i + 1].isdigit():
            limit = int(args[i + 1])
            i += 2
            continue
        if a.startswith("--limit=") and a.split("=", 1)[1].isdigit():
            limit = int(a.split("=", 1)[1])
            i += 1
            continue
        cleaned.append(a)
        i += 1
    args = cleaned

    if not args:
        print('Usage: python src/aros_details_main.py '
              '"input.xlsx" [output.xlsx] [--limit N] [--log]')
        return

    input_file = args[0]
    output_file = (
        args[1] if len(args) > 1
        else ArosExcel.default_output_for(input_file)
    )
    run_aros(input_file, output_file, limit=limit, log=want_log)


if __name__ == "__main__":
    main()
