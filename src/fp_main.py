"""
False-Positive SHA1 tool entry point.

Reads a WK34 "False Positive" spreadsheet, and for each row looks up the
app in ALP by ASIN, drills into the matching version's Security manual
workflow, finds the asset whose Asset ID matches the row's assetid, and
writes that asset's Asset SHA1 back into a new 'Asset_SHA1' column.

Rows are grouped by ASIN so each app is opened only once, and only the
versions actually referenced by the spreadsheet are visited.

Usage:
    python src/fp_main.py                       # uses DEFAULT_FILE below
    python src/fp_main.py "C:\\path\\to\\WK34.xlsx"
"""

import sys
import time
from collections import defaultdict, OrderedDict

from fp.services.fp_service import FpService
from fp.excel_fp import Wk34Excel


DEFAULT_FILE = "WK34- False Positive.xlsx"

MANUAL_CHECK = "MANUAL_CHECK"

# Process only the first N ASIN groups (for testing). None = all.
LIMIT = None


def format_duration(seconds):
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


def _is_real_sha1(value):
    v = str(value or "").strip().lower()
    return len(v) == 40 and all(c in "0123456789abcdef" for c in v)


def run_fp(excel_file, limit=LIMIT):
    excel = Wk34Excel(excel_file)
    excel.load()
    records = excel.get_records()

    # Group rows by ASIN, preserving first-seen order.
    by_asin = OrderedDict()
    for rec in records:
        by_asin.setdefault(rec["asin"], []).append(rec)

    asins = list(by_asin.keys())
    if limit is not None:
        asins = asins[:limit]

    total_rows = sum(len(by_asin[a]) for a in asins)

    print("=" * 70)
    print(f"FALSE-POSITIVE SHA1 FLOW - {len(asins)} apps, {total_rows} rows")
    if limit is not None:
        print(f"(LIMIT active: only first {limit} apps)")
    print(f"Excel: {excel_file}")
    print("=" * 70)

    tally = {"filled": 0, "manual_check": 0, "errors": 0, "skipped": 0}

    if not asins:
        print("No rows found. Check the spreadsheet.")
        return tally

    fp = FpService()

    try:
        fp.start()
        batch_start = time.monotonic()

        for ai, asin in enumerate(asins, start=1):
            rows = by_asin[asin]
            app_name = rows[0].get("app_name", "")
            prefix = f"[{ai}/{len(asins)}] {asin} {app_name[:30]}"

            # Resume: rows that already have a real SHA1 are done. If ALL
            # rows for this ASIN are done, skip the whole app.
            pending = [
                r for r in rows
                if not _is_real_sha1(excel.get_result(r["row"]))
            ]
            if not pending:
                print(f"{prefix} -> SKIP (all rows done)")
                tally["skipped"] += len(rows)
                continue

            try:
                sku = fp.find_app_sku(asin)
                if not sku:
                    print(f"{prefix} -> NO/AMBIGUOUS APP -> MANUAL_CHECK")
                    for r in pending:
                        excel.write_result(r["row"], MANUAL_CHECK, MANUAL_CHECK)
                        tally["manual_check"] += 1
                    excel.save(excel_file)
                    continue

                # Group this ASIN's pending rows by version.
                by_version = defaultdict(list)
                for r in pending:
                    by_version[r["version"]].append(r)

                app_filled = 0
                app_manual = 0

                for version, vrows in by_version.items():
                    if version is None:
                        # No usable version -> manual.
                        for r in vrows:
                            excel.write_result(
                                r["row"], MANUAL_CHECK, MANUAL_CHECK
                            )
                            app_manual += 1
                        continue

                    targets = {r["assetid"] for r in vrows}
                    # Use any row's date to guide workflow ordering.
                    excel_date = next(
                        (r["date"] for r in vrows if r["date"]), None
                    )

                    # Phase 1: certification-workflow SECURITY_GROUP.
                    sha1_map = fp.collect_version_sha1_map(
                        fp.page, sku, version, targets, excel_date
                    )

                    # Phase 2: for any assetids not found in Phase 1, fall
                    # back to the Binary Files tab across a +/-5 version
                    # window (the Excel version can be wrong).
                    missing = {
                        a for a in targets
                        if not (sha1_map.get(a) and sha1_map[a][0])
                    }
                    if missing:
                        fp.log(f"    Phase2 fallback for: {sorted(missing)}")
                        bin_map = fp.collect_binary_tab_sha1_map(
                            fp.page, sku, version, missing
                        )
                        for aid, pair in bin_map.items():
                            if aid not in sha1_map or not sha1_map[aid][0]:
                                sha1_map[aid] = pair

                    for r in vrows:
                        pair = sha1_map.get(r["assetid"])
                        sha1 = pair[0] if pair else ""
                        page_sha256 = pair[1] if pair else ""

                        # Match on assetid; record BOTH the Asset SHA1 and
                        # the Asset SHA256 read from the page.
                        if _is_real_sha1(sha1):
                            excel.write_result(r["row"], sha1, page_sha256)
                            app_filled += 1
                        else:
                            excel.write_result(
                                r["row"], MANUAL_CHECK, MANUAL_CHECK
                            )
                            app_manual += 1

                excel.save(excel_file)
                tally["filled"] += app_filled
                tally["manual_check"] += app_manual
                print(f"{prefix} -> {sku}: "
                      f"filled={app_filled} manual={app_manual}")

            except Exception as exc:  # keep the batch going
                print(f"{prefix} -> ERROR: {exc}")
                tally["errors"] += 1
                try:
                    excel.save(excel_file)
                except Exception:
                    pass

        elapsed = time.monotonic() - batch_start

        print()
        print("=" * 70)
        print("FALSE-POSITIVE SHA1 FLOW COMPLETE")
        print("=" * 70)
        print(f"  Apps        : {len(asins)}")
        print(f"  Rows        : {total_rows}")
        print(f"  SHA1 filled : {tally['filled']}")
        print(f"  Manual check: {tally['manual_check']}")
        print(f"  Errors      : {tally['errors']}")
        print(f"  Skipped     : {tally['skipped']}")
        print(f"  Time taken  : {format_duration(elapsed)}")
        processed = tally['filled'] + tally['manual_check'] + tally['errors']
        if processed:
            print(f"  Avg/row     : {elapsed / processed:.1f}s")
        print("=" * 70)

    finally:
        try:
            excel.save(excel_file)
        except Exception:
            pass
        fp.close()

    return tally


def main():
    excel_file = sys.argv[1] if len(sys.argv) > 1 else DEFAULT_FILE
    run_fp(excel_file)


if __name__ == "__main__":
    main()
