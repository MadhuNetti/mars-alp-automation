"""
ALP flow entry point.

Reads a MARS-populated Excel (packages + SHA256), then for each package
searches ALP, finds the binary whose SHA256 matches, and writes the
collected details back to the same row. Rows with no match are flagged
NO_MATCH for manual inspection.

Usage:
    python src/alp_main.py                      # uses DEFAULT_FILE below
    python src/alp_main.py "C:\\path\\to\\file.xlsx"
"""

import sys
import time

from alp.services.alp_service import AlpService, ALP_RESULT_COLUMNS
from excel.handler import ExcelHandler


DEFAULT_FILE = "rssfeed_populated.xlsx"

# Process only the first N package rows (for testing). None = all rows.
LIMIT = None


def format_duration(seconds):
    """Format a duration in seconds as 'Hh Mm Ss'."""
    seconds = int(seconds)
    hours, rem = divmod(seconds, 3600)
    minutes, secs = divmod(rem, 60)
    parts = []
    if hours:
        parts.append(f"{hours}h")
    if minutes or hours:
        parts.append(f"{minutes}m")
    parts.append(f"{secs}s")
    return " ".join(parts)


def run_alp(excel_file, limit=LIMIT, log=False):
    """
    Run the full ALP flow against `excel_file` (reads AND writes the
    same file). Returns the tally dict.

    If `log` is True, a detailed reason-log is written next to the
    Excel (which versions were checked, each binary's SHA256, etc.), so
    MANUAL_CHECK rows can be diagnosed.
    """

    excel = ExcelHandler(excel_file)
    excel.load()
    records = excel.get_package_records()

    if limit is not None:
        records = records[:limit]

    total = len(records)

    print("=" * 70)
    print(f"ALP FLOW - {total} package rows to process")
    if limit is not None:
        print(f"(LIMIT active: only first {limit} rows)")
    print(f"Excel: {excel_file}")
    print("=" * 70)

    tally = {
        "matched": 0,
        "live_fallback": 0,
        "manual_check": 0,
        "errors": 0,
        "skipped": 0,
    }

    if total == 0:
        print("No package rows found. Run the MARS flow first.")
        return tally

    alp = AlpService()

    # Optional detailed reason-log (diagnoses MANUAL_CHECK rows).
    log_handle = None
    if log:
        from datetime import datetime
        from pathlib import Path
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        log_path = str(Path(excel_file).with_name(
            f"{Path(excel_file).stem}_alp_{stamp}.log"
        ))
        log_handle = open(log_path, "w", encoding="utf-8")
        alp.log_file = log_handle
        alp.verbose = True
        print(f"Detailed log: {log_path}")

    try:
        alp.start()

        # Start timing AFTER manual login, so only batch processing is
        # measured.
        batch_start = time.monotonic()

        for i, record in enumerate(records, start=1):
            row = record["row"]
            package = record["package"]
            sha256 = record["sha256"]

            prefix = f"[{i}/{total}] {package}"

            # Resume support: skip rows that already have a real result,
            # but RETRY rows previously flagged MANUAL_CHECK (and legacy
            # flags) so they get another chance / the live fallback.
            existing = excel.get_value(row, "App_Title")
            existing = str(existing).strip() if existing is not None else ""
            RETRY_FLAGS = {
                "MANUAL_CHECK", "NO_MATCH", "NO_MALWARE_ACCESS",
                "VERSION_UNAVAILABLE", "TOO_MANY_RESULTS",
            }
            if existing and existing not in RETRY_FLAGS:
                print(f"{prefix} -> SKIP (already processed)")
                tally["skipped"] += 1
                continue

            if not sha256:
                print(f"{prefix} -> SKIP (no SHA256 in Excel)")
                tally["skipped"] += 1
                continue

            try:
                info, status = alp.process_package(package, sha256)

                if info is None:
                    info = {name: "MANUAL_CHECK" for name in ALP_RESULT_COLUMNS}

                # Read and write the SAME file.
                excel.write_alp_results(row, info, ALP_RESULT_COLUMNS)
                excel.save(excel_file)

                print(f"{prefix} -> {status}")

                if status.startswith("MATCH"):
                    tally["matched"] += 1
                elif status.startswith("LIVE FALLBACK"):
                    tally["live_fallback"] += 1
                else:
                    # Everything else is flagged MANUAL_CHECK in the Excel.
                    tally["manual_check"] += 1

            except Exception as exc:  # keep the batch going
                print(f"{prefix} -> ERROR: {exc}")
                tally["errors"] += 1

        elapsed = time.monotonic() - batch_start

        print()
        print("=" * 70)
        print("ALP FLOW COMPLETE")
        print("=" * 70)
        print(f"  Total       : {total}")
        print(f"  Matched     : {tally['matched']}")
        print(f"  Live fallbk : {tally['live_fallback']}")
        print(f"  Manual check: {tally['manual_check']}")
        print(f"  Errors      : {tally['errors']}")
        print(f"  Skipped     : {tally['skipped']}")
        print(f"  Time taken: {format_duration(elapsed)}")
        if total:
            print(f"  Avg/row   : {elapsed / total:.1f}s")
        print("=" * 70)

    finally:
        excel.save(excel_file)
        alp.close()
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
    excel_file = args[0] if args else DEFAULT_FILE
    run_alp(excel_file, log=want_log)


if __name__ == "__main__":
    main()
