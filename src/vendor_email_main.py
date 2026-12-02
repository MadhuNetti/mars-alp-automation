"""
Vendor Email collector entry point.

For each vendor code, navigates directly to the ALP vendor-details page
(no search) and collects vendor name, contact email, and the User List
emails. Writes a results Excel with:

    vendor_code | vendor_link (clickable) | vendor_name | vendor_email
        | userlist

Resume-safe (skips rows already resolved) and crash-safe (saves after
every row). Supports --limit N and --log.

Usage:
    python src/vendor_email_main.py "email analysis sept.xlsx"
    python src/vendor_email_main.py "input.xlsx" "output.xlsx" [--limit N] [--log]

Split the input for a team first (optional):
    python src/vendor_email_main.py "email analysis sept.xlsx" --split 5
"""

import sys
import time
from datetime import datetime
from pathlib import Path

from vendor.services.vendor_service import VendorService
from vendor.excel_vendor import VendorExcel, RESULT_COLUMNS, MANUAL_CHECK


LIMIT = None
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


def run_vendor(input_file, output_file, limit=LIMIT, log=False):
    excel = VendorExcel(input_file)
    records = excel.load()
    if limit is not None:
        records = records[:limit]

    total = len(records)
    print("=" * 70)
    print(f"VENDOR EMAIL COLLECTION - {total} vendor codes")
    print(f"Input : {input_file}")
    print(f"Output: {output_file}")
    print("=" * 70)

    tally = {"collected": 0, "not_found": 0, "manual_check": 0,
             "errors": 0, "skipped": 0}
    results = []
    if total == 0:
        print("No vendor codes found.")
        return tally

    log_handle = None
    if log:
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        log_path = str(Path(output_file).with_name(
            f"{Path(output_file).stem}_{stamp}.log"))
        log_handle = open(log_path, "w", encoding="utf-8")
        print(f"Detailed log: {log_path}")

    svc = VendorService()
    if log_handle is not None:
        svc.log_file = log_handle

    def save():
        VendorExcel.write_results(results, output_file)

    try:
        svc.start()
        batch_start = time.monotonic()
        last_beat = batch_start

        for i, rec in enumerate(records, start=1):
            code = rec["vendor_code"]
            prefix = f"[{i}/{total}] {code}"

            # Resume: keep already-resolved rows verbatim.
            existing = rec.get("existing_row", {})
            if VendorExcel.is_done(existing):
                preserved = dict(existing)
                preserved.setdefault("vendor_code", code)
                results.append(preserved)
                tally["skipped"] += 1
                if i % 50 == 0:
                    print(f"{prefix} -> SKIP (already done)")
                continue

            try:
                values = svc.collect_vendor(code)
                results.append(values)
                name = str(values.get("vendor_name", "")).strip()
                if name == "NOT_FOUND":
                    tally["not_found"] += 1
                elif name in ("", MANUAL_CHECK):
                    tally["manual_check"] += 1
                else:
                    tally["collected"] += 1
                print(f"{prefix} -> {values.get('vendor_name')} | "
                      f"{values.get('vendor_email')}")
                save()
            except Exception as exc:
                svc.log(f"  {code}: ERROR {exc}")
                print(f"{prefix} -> ERROR: {exc}")
                results.append({
                    "vendor_code": code,
                    "vendor_link": f"{svc.ALP_URL}vendorDetails/code/{code}",
                    "vendor_name": MANUAL_CHECK,
                    "vendor_email": MANUAL_CHECK,
                    "userlist": MANUAL_CHECK,
                })
                tally["errors"] += 1
                save()

            now = time.monotonic()
            if now - last_beat >= HEARTBEAT_SECONDS:
                done = i
                rate = done / (now - batch_start) if now > batch_start else 0
                print(f"    ... {done}/{total} done "
                      f"({format_duration(now - batch_start)}, "
                      f"{rate*60:.0f}/min)")
                last_beat = now

        save()
        elapsed = time.monotonic() - batch_start
        print()
        print("=" * 70)
        print("VENDOR EMAIL COLLECTION COMPLETE")
        print("=" * 70)
        print(f"  Vendor codes : {total}")
        print(f"  Collected    : {tally['collected']}")
        print(f"  Not found    : {tally['not_found']}")
        print(f"  Manual check : {tally['manual_check']}")
        print(f"  Errors       : {tally['errors']}")
        print(f"  Skipped      : {tally['skipped']}")
        print(f"  Time taken   : {format_duration(elapsed)}")
        print(f"  Output       : {output_file}")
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

    # --split N : just split the input into N chunk files and exit.
    if "--split" in args:
        si = args.index("--split")
        parts = int(args[si + 1]) if si + 1 < len(args) and \
            args[si + 1].isdigit() else 0
        files = [a for a in args if a != "--split" and not a.isdigit()]
        if not files or parts < 1:
            print('Usage: ... "input.xlsx" --split N')
            return
        made = VendorExcel.split(files[0], parts)
        print(f"Split into {len(made)} files:")
        for name, n in made:
            print(f"  {name}  ({n} codes)")
        return

    # optional --limit N
    limit = LIMIT
    cleaned = []
    i = 0
    while i < len(args):
        a = args[i]
        if a in ("--limit", "-n") and i + 1 < len(args) and args[i + 1].isdigit():
            limit = int(args[i + 1]); i += 2; continue
        if a.startswith("--limit=") and a.split("=", 1)[1].isdigit():
            limit = int(a.split("=", 1)[1]); i += 1; continue
        cleaned.append(a); i += 1
    args = cleaned

    if not args:
        print('Usage: python src/vendor_email_main.py "input.xlsx" '
              '[output.xlsx] [--limit N] [--log]')
        return
    input_file = args[0]
    output_file = (args[1] if len(args) > 1
                   else VendorExcel.default_output_for(input_file))
    run_vendor(input_file, output_file, limit=limit, log=want_log)


if __name__ == "__main__":
    main()
