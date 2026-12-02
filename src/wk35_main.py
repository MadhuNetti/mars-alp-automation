"""
WK35 collector entry point.

For each row of the WK35 spreadsheet (date + asin + assetid), searches
ALP by ASIN, then DESCENDS the app's versions from the landed one --
bounded by a date window derived from the row's date -- checking each
version's Certification Workflow (SECURITY_GROUP) and Binary Files tab
for the row's assetid. On a match it collects the asset's SHA1/SHA256
plus the app's General Information (title, status, ASINs, version,
ALP link), and writes a new results Excel.

Usage:
    python src/wk35_main.py "FILES\\week35(aug23-29).xlsx"
    python src/wk35_main.py "input.xlsx" "output.xlsx"
"""

import sys
import time
from datetime import datetime, timedelta
from pathlib import Path

from fp.services.fp_service import FpService
from wk35.excel_wk35 import Wk35Excel


MANUAL_CHECK = "MANUAL_CHECK"

# Date buffer (days) around each row's date. The Excel week is e.g.
# Aug 23-29 but certification dates spill a little outside it, so we
# widen the window by this many days on each side.
DATE_BUFFER_DAYS = 3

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


def run_wk35(input_file, output_file, limit=LIMIT):
    excel = Wk35Excel(input_file)
    records = excel.load()
    if limit is not None:
        records = records[:limit]

    total = len(records)
    print("=" * 70)
    print(f"WK35 FLOW - {total} rows")
    print(f"Input : {input_file}")
    print(f"Output: {output_file}")
    print("=" * 70)

    tally = {"matched": 0, "manual_check": 0, "errors": 0, "skipped": 0}
    results = []

    if total == 0:
        print("No rows found.")
        return tally

    # A detailed reason-log alongside the output: the console stays
    # clean, but every version/workflow/date decision is captured here so
    # MANUAL_CHECK rows can be diagnosed.
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    log_path = str(Path(output_file).with_name(
        f"{Path(output_file).stem}_{stamp}.log"
    ))
    log_handle = open(log_path, "w", encoding="utf-8")
    print(f"Detailed log: {log_path}")

    fp = FpService()
    fp.log_file = log_handle

    try:
        fp.start()
        batch_start = time.monotonic()

        for i, rec in enumerate(records, start=1):
            asin = rec["asin"]
            assetid = rec["assetid"]
            row_date = rec["date"]
            prefix = f"[{i}/{total}] {asin} asset={assetid}"
            fp.log("")
            fp.log("=" * 60)
            fp.log(f"{prefix}  date={row_date}")

            if not asin:
                print(f"{prefix} -> SKIP (no ASIN)")
                tally["skipped"] += 1
                continue

            # Resume: if this row already has a real (40-hex) Asset_SHA1
            # from a previous run, keep it and don't re-process. Only
            # MANUAL_CHECK / empty rows are retried.
            prev = str(rec.get("existing_sha1", "")).strip().lower()
            if len(prev) == 40 and all(c in "0123456789abcdef" for c in prev):
                print(f"{prefix} -> SKIP (already resolved)")
                tally["skipped"] += 1
                # Preserve the full already-collected row verbatim.
                preserved = dict(rec.get("existing_row", {}))
                preserved.setdefault("date", row_date)
                preserved.setdefault("asin", asin)
                preserved.setdefault("assetid", assetid)
                results.append(preserved)
                continue

            base = {
                "date": row_date,
                "asin": asin,
                "assetid": assetid,
                "App_Title": MANUAL_CHECK,
                "App_Status": MANUAL_CHECK,
                "Live_ASIN": MANUAL_CHECK,
                "Test_ASIN": MANUAL_CHECK,
                "Version": MANUAL_CHECK,
                "ALP_Link": MANUAL_CHECK,
                "Asset_SHA1": MANUAL_CHECK,
                "Asset_SHA256": MANUAL_CHECK,
            }

            try:
                sku = fp.find_app_sku(asin)
                if not sku:
                    fp.log(f"  RESULT: NO/AMBIGUOUS APP -> MANUAL_CHECK")
                    print(f"{prefix} -> NO/AMBIGUOUS APP -> MANUAL_CHECK")
                    results.append(base)
                    tally["manual_check"] += 1
                    continue

                # find_asset_descending lands on a real app page and
                # reads the version list itself, so no pre-navigation is
                # needed here.
                app_page = fp.page

                # Date window from the row date +/- buffer.
                if row_date is not None:
                    date_lo = row_date - timedelta(days=DATE_BUFFER_DAYS)
                    date_hi = row_date + timedelta(days=DATE_BUFFER_DAYS)
                else:
                    # No date -> effectively unbounded window.
                    date_lo = datetime(2000, 1, 1)
                    date_hi = datetime(2100, 1, 1)

                fp.log(f"  SKU={sku}  date window: "
                       f"{date_lo.date()} .. {date_hi.date()}")

                version, sha1, sha256 = fp.find_asset_descending(
                    app_page, sku, assetid, date_lo, date_hi
                )

                if not sha1:
                    fp.log(f"  RESULT: NOT FOUND -> MANUAL_CHECK")
                    print(f"{prefix} -> NOT FOUND -> MANUAL_CHECK")
                    results.append(base)
                    tally["manual_check"] += 1
                    continue

                info = fp.collect_general_info(app_page, sku, version)
                base.update({
                    "App_Title": info.get("App_Title") or MANUAL_CHECK,
                    "App_Status": info.get("Version_Status") or MANUAL_CHECK,
                    "Live_ASIN": info.get("Live_ASIN") or "NA",
                    "Test_ASIN": info.get("Test_ASIN") or "NA",
                    "Version": version,
                    "ALP_Link": info.get("ALP_Link") or "",
                    "Asset_SHA1": sha1,
                    "Asset_SHA256": sha256 or "NA",
                })
                results.append(base)
                tally["matched"] += 1
                fp.log(f"  RESULT: MATCH v{version} {base['App_Title']} "
                       f"[{base['App_Status']}] sha1={sha1}")
                print(f"{prefix} -> MATCH v{version} "
                      f"{base['App_Title']} [{base['App_Status']}]")

                # Save progress after each match (crash-safe).
                Wk35Excel.write_results(results, output_file)

            except Exception as exc:
                fp.log(f"  RESULT: ERROR: {exc}")
                print(f"{prefix} -> ERROR: {exc}")
                results.append(base)
                tally["errors"] += 1

        Wk35Excel.write_results(results, output_file)
        elapsed = time.monotonic() - batch_start

        print()
        print("=" * 70)
        print("WK35 FLOW COMPLETE")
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
            Wk35Excel.write_results(results, output_file)
        except Exception:
            pass
        fp.close()
        try:
            log_handle.close()
        except Exception:
            pass

    return tally


def main():
    if len(sys.argv) < 2:
        print('Usage: python src/wk35_main.py "week35.xlsx" [output.xlsx]')
        return
    input_file = sys.argv[1]
    output_file = (
        sys.argv[2] if len(sys.argv) > 2
        else Wk35Excel.default_output_for(input_file)
    )
    run_wk35(input_file, output_file)


if __name__ == "__main__":
    main()
