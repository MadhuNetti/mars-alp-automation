"""
Debug Certificate collector entry point.

For each row of the debug-data spreadsheet (package + sha256 + optional
App Name), this tool:

    1. Searches ALP by PACKAGE and opens the app matching the Excel
       App Name (or the first result app when no App Name is given).
    2. Finds the binary whose Malware Detection Results "Asset SHA256"
       equals the Excel sha256 -- checking the landed version's binaries
       first, then descending the app's non-beta versions (newest first).
    3. Reads the ESET Scan Result "Result Details" JSON for that binary
       and extracts the signingCertificateIssuer + signingCertificateSubject
       genes from fastScanResult (stored as full JSON strings).
    4. Collects App Title / Live ASIN / Test ASIN / Version / ALP link.

Unresolved rows are written as MANUAL_CHECK so they can be re-run later
(pass a previous results file back in to resume only those rows).

Usage:
    python src/debug_certificate_main.py "debug_data_results.xlsx"
    python src/debug_certificate_main.py "input.xlsx" "output.xlsx"
"""

import sys
import threading
import time

from debugcert.excel_debugcert import (
    DebugCertExcel,
    RESULT_COLUMNS,
    MANUAL_CHECK,
)
from debugcert.services.debugcert_service import DebugCertService


LIMIT = None  # process only first N rows (testing); None = all

# How often the "still running" heartbeat prints while a single row is
# being processed (seconds).
HEARTBEAT_SECONDS = 20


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


class Heartbeat:
    """
    Background 'still working' ticker so the console shows the tool is
    alive during long per-row ALP navigation. Prints an elapsed-time
    line every HEARTBEAT_SECONDS while active. Thread-based so it keeps
    ticking even while a synchronous Playwright call is in flight.
    """

    def __init__(self, interval=HEARTBEAT_SECONDS):
        self.interval = interval
        self._label = ""
        self._row_start = None
        self._stop = threading.Event()
        self._thread = None

    def start(self):
        self._thread = threading.Thread(target=self._run, daemon=True)
        self._thread.start()

    def begin_row(self, label):
        self._label = label
        self._row_start = time.monotonic()

    def end_row(self):
        self._row_start = None

    def stop(self):
        self._stop.set()
        if self._thread:
            self._thread.join(timeout=1)

    def _run(self):
        while not self._stop.wait(self.interval):
            start = self._row_start
            if start is None:
                continue
            waited = time.monotonic() - start
            # Only chirp once a row has been running a while.
            if waited >= self.interval - 0.5:
                print(f"    ... still working on {self._label} "
                      f"({format_duration(waited)})")


def run_debug_certificate(input_file, output_file, limit=LIMIT):
    excel = DebugCertExcel(input_file)
    records = excel.load()
    if limit is not None:
        records = records[:limit]

    total = len(records)
    print("=" * 70)
    print(f"DEBUG CERTIFICATE FLOW - {total} rows")
    print(f"Input : {input_file}")
    print(f"Output: {output_file}")
    print("=" * 70)

    tally = {"matched": 0, "manual_check": 0, "errors": 0, "skipped": 0}
    results = []

    if total == 0:
        print("No rows with a sha256 found.")
        return tally

    # No log file is written -- only the output Excel is produced. The
    # service's log() calls become no-ops (they only write when a
    # log_file handle is attached).
    svc = DebugCertService()

    heartbeat = Heartbeat()

    def save():
        DebugCertExcel.write_results(results, output_file)

    try:
        svc.start()
        heartbeat.start()
        batch_start = time.monotonic()

        for i, rec in enumerate(records, start=1):
            package = rec["package"]
            sha256 = rec["sha256"]
            app_name = rec["app_name"]
            prefix = f"[{i}/{total}] {package}"
            svc.log("")
            svc.log("=" * 60)
            svc.log(f"{prefix}  sha256={sha256}  app_name={app_name!r}")

            # Resume: if this row already carries resolved cert data from
            # a previous run, keep it verbatim and skip re-processing.
            existing = rec.get("existing_row", {})
            if DebugCertExcel.is_resolved(existing):
                print(f"{prefix} -> SKIP (already resolved)")
                tally["skipped"] += 1
                preserved = dict(existing)
                preserved.setdefault("Package", package)
                preserved.setdefault("sha256", sha256)
                preserved.setdefault("App_Name", app_name)
                results.append(preserved)
                continue

            heartbeat.begin_row(prefix)
            try:
                values, status = svc.process_row(package, app_name, sha256)
                results.append(values)

                resolved = (
                    values.get("signingCertificateIssuer") not in
                    (MANUAL_CHECK, None)
                    and str(values.get("signingCertificateIssuer")).strip()
                    not in ("", MANUAL_CHECK)
                )
                if status.startswith("MATCH"):
                    tally["matched"] += 1
                    print(f"{prefix} -> {status}")
                else:
                    tally["manual_check"] += 1
                    print(f"{prefix} -> {status}")

                svc.log(f"  RESULT: {status}")

                # Save progress after each row (crash-safe).
                save()

            except Exception as exc:
                svc.log(f"  RESULT: ERROR: {exc}")
                print(f"{prefix} -> ERROR: {exc}")
                base = {c: MANUAL_CHECK for c in RESULT_COLUMNS}
                base["Package"] = package
                base["sha256"] = sha256
                base["App_Name"] = app_name or MANUAL_CHECK
                results.append(base)
                tally["errors"] += 1
                save()
            finally:
                heartbeat.end_row()

        save()
        elapsed = time.monotonic() - batch_start

        print()
        print("=" * 70)
        print("DEBUG CERTIFICATE FLOW COMPLETE")
        print("=" * 70)
        print(f"  Rows         : {total}")
        print(f"  Matched      : {tally['matched']}")
        print(f"  Manual check : {tally['manual_check']}")
        print(f"  Errors       : {tally['errors']}")
        print(f"  Skipped      : {tally['skipped']}")
        print(f"  Time taken   : {format_duration(elapsed)}")
        print(f"  Output       : {output_file}")
        print("=" * 70)

    finally:
        heartbeat.stop()
        try:
            save()
        except Exception:
            pass
        svc.close()

    return tally


def main():
    # Parse args: input [output] [--limit N]. --limit may appear anywhere;
    # output is the first non-flag positional after the input.
    args = sys.argv[1:]
    limit = LIMIT
    positional = []
    i = 0
    while i < len(args):
        a = args[i]
        if a in ("--limit", "-n"):
            if i + 1 < len(args) and args[i + 1].isdigit():
                limit = int(args[i + 1])
                i += 2
                continue
            print("  --limit needs a number, e.g. --limit 5")
            return
        if a.startswith("--limit="):
            val = a.split("=", 1)[1]
            if val.isdigit():
                limit = int(val)
            else:
                print("  --limit needs a number, e.g. --limit=5")
                return
            i += 1
            continue
        positional.append(a)
        i += 1

    if not positional:
        print('Usage: python src/debug_certificate_main.py '
              '"debug_data_results.xlsx" [output.xlsx] [--limit N]')
        return

    input_file = positional[0]
    output_file = (
        positional[1] if len(positional) > 1
        else DebugCertExcel.default_output_for(input_file)
    )
    run_debug_certificate(input_file, output_file, limit=limit)


if __name__ == "__main__":
    main()
