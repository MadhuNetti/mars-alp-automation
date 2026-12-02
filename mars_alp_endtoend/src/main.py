"""
MARS flow entry point.

Reads an Excel of SHA256 values, searches MARS for each, extracts the
package name, and writes it into the Package column of the output Excel.

Usage:
    python src/main.py "C:\\path\\to\\rssfeed.xlsx"
    python src/main.py "input.xlsx" "output.xlsx"
"""

import sys
import time

from mars.services.mars_service import MarsService
from excel.handler import ExcelHandler


def _default_output_for(input_file):
    """Derive '<input>_results.xlsx' next to the input file."""
    from pathlib import Path
    p = Path(input_file)
    return str(p.with_name(f"{p.stem}_results{p.suffix or '.xlsx'}"))

# Security columns captured from the MARS report (alongside Package).
MARS_SECURITY_COLUMNS = [
    "Security_Risk_Level",
    "Detection_Name",
    "Privacy_Risk",
    "Risks",
]

# Additional App Properties fields captured from the report.
MARS_APP_COLUMNS = [
    "App_Name",
    "App_SHA1",
    "App_SHA256",
    "Version_Code",
]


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


def run_mars(input_file, output_file, pause_at_end=True):
    """
    Run the full MARS flow: read SHA256 values from `input_file`,
    populate the Package column, and save to `output_file`.

    `pause_at_end` controls the "press Enter to close" prompt; the
    orchestrator (run_all) passes False so it can flow into ALP.

    Returns True if MARS ran (started successfully), False otherwise.
    """

    print()
    print("=" * 70)
    print("MARS FLOW")
    print("=" * 70)
    print(f"Input Excel : {input_file}")
    print(f"Output Excel: {output_file}")
    print("=" * 70)

    excel = ExcelHandler(input_file)
    excel.load()
    records = excel.get_sha256_values()

    print()
    print(f"Total SHA256 records: {len(records)}")

    if not records:
        print("No SHA256 records found.")
        return False

    mars = MarsService()

    try:
        mars.start()

        # Start timing AFTER login, so only batch processing is measured.
        batch_start = time.monotonic()

        print()
        print("=" * 70)
        print("MARS SESSION READY")
        print("=" * 70)
        print()

        for index, record in enumerate(records, start=1):

            row = record["row"]
            sha256 = record["sha256"]

            prefix = f"[{index}/{len(records)}] {sha256}"

            # Resume support: skip rows already fully processed (they have
            # both the Package and the security info). Rows that only have
            # a Package from an older run are re-processed to backfill the
            # security columns.
            if excel.has_value(row, "Package") and excel.has_value(
                row, "Security_Risk_Level"
            ):
                print(f"{prefix} -> SKIP (already processed)")
                continue

            try:
                found = mars.search_sha256(sha256)

                if not found:
                    print(f"{prefix} -> NOT FOUND")
                    continue

                # Collect the security fields first (they live in the
                # ScanSummary / SecurityInformation sections of the report).
                security = mars.get_security_info()

                mars.open_app_properties()
                package_name = mars.get_package_name()
                app_props = mars.get_app_properties()

                excel.set_package(row=row, package=package_name)
                excel.write_columns(row, security, MARS_SECURITY_COLUMNS)
                excel.write_columns(row, app_props, MARS_APP_COLUMNS)
                excel.save(output_file)

                mars.close_current_report_tab()

                risk = security.get("Security_Risk_Level", "")
                print(f"{prefix} -> {package_name}  [{risk}]")

            except Exception as error:
                print(f"{prefix} -> ERROR: {error}")
                continue

        excel.save(output_file)

        elapsed = time.monotonic() - batch_start

        print()
        print("=" * 70)
        print("MARS FLOW COMPLETE")
        print("=" * 70)
        print(f"Output saved to: {output_file}")
        print(f"Time taken: {format_duration(elapsed)}")
        if records:
            print(f"Avg/record: {elapsed / len(records):.1f}s")
        print("=" * 70)

        if pause_at_end:
            input(
                "All SHA256 records processed. Press Enter to close MARS..."
            )

        return True

    finally:
        mars.close()


def main():
    if len(sys.argv) < 2:
        print('Usage: python src/main.py "C:\\path\\to\\rssfeed.xlsx" [output.xlsx]')
        return

    input_file = sys.argv[1]
    output_file = (
        sys.argv[2] if len(sys.argv) > 2
        else _default_output_for(input_file)
    )

    run_mars(input_file, output_file)


if __name__ == "__main__":
    main()
