"""
AROS details collection Excel loader + results writer.

Input sheet (active) needs: date, asin, assetid (matched
case-insensitively).

Output columns:
    date, asin, assetid, App_Title, App_Status, Live_ASIN, Test_ASIN,
    Version, Workflow_Start_Date, Match_Source, ALP_Link (clickable),
    Asset_SHA1, Asset_SHA256
"""

from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font


def _coerce_date(value):
    """
    Return a datetime for `value`, whether it is already a datetime or a
    string like '9/12/2026 0:00', '9/12/2026', '2026-09-12', etc.
    Returns None if it can't be parsed.
    """
    if isinstance(value, datetime):
        return value
    if value is None:
        return None
    text = str(value).strip()
    if not text:
        return None
    # Drop a trailing time part if present (we only need the date).
    date_part = text.split()[0]
    fmts = (
        "%m/%d/%Y", "%m/%d/%y", "%Y-%m-%d", "%d/%m/%Y",
        "%m-%d-%Y", "%Y/%m/%d",
    )
    for fmt in fmts:
        try:
            return datetime.strptime(date_part, fmt)
        except ValueError:
            continue
    # Last resort: try the whole string with a couple of datetime fmts.
    for fmt in ("%m/%d/%Y %H:%M", "%Y-%m-%d %H:%M:%S"):
        try:
            return datetime.strptime(text, fmt)
        except ValueError:
            continue
    return None


RESULT_COLUMNS = [
    "date",
    "asin",
    "assetid",
    "App_Title",
    "App_Status",
    "Live_ASIN",
    "Test_ASIN",
    "Version",
    "Workflow_Start_Date",
    "Match_Source",
    "ALP_Link",
    "Asset_SHA1",
    "Asset_SHA256",
]

MANUAL_CHECK = "MANUAL_CHECK"


class ArosExcel:

    COL_ASIN = "asin"
    COL_ASSETID = "assetid"
    COL_DATE = "date"

    def __init__(self, input_path):
        self.input_path = Path(input_path)
        self._records = []

    def load(self):
        wb = load_workbook(self.input_path, read_only=True, data_only=True)
        ws = wb.active
        rows = ws.iter_rows(min_row=1, values_only=True)
        header = next(rows)

        idx = {}
        for i, name in enumerate(header):
            if name is not None:
                idx[str(name).strip().lower()] = i

        for req in (self.COL_ASIN, self.COL_ASSETID):
            if req not in idx:
                raise ValueError(
                    f"Column {req!r} not found in {self.input_path.name}. "
                    f"Found: {sorted(idx.keys())}"
                )

        ai = idx[self.COL_ASIN]
        ti = idx[self.COL_ASSETID]
        di = idx.get(self.COL_DATE)
        pi = idx.get("packagename")
        # For resume: detect an existing results file (has Asset_SHA1).
        s1i = idx.get("asset_sha1")

        rownum = 1
        for r in rows:
            rownum += 1
            if not r or all(c is None for c in r):
                continue
            asin = r[ai] if ai < len(r) else None
            assetid = r[ti] if ti < len(r) else None
            if not assetid:
                continue
            date_raw = r[di] if (di is not None and di < len(r)) else None
            date_val = _coerce_date(date_raw)
            package = ""
            if pi is not None and pi < len(r) and r[pi] is not None:
                package = str(r[pi]).strip()

            existing_sha1 = ""
            if s1i is not None and s1i < len(r) and r[s1i] is not None:
                existing_sha1 = str(r[s1i]).strip()

            existing_row = {}
            for col in RESULT_COLUMNS:
                ci = idx.get(col.lower())
                if ci is not None and ci < len(r) and r[ci] is not None:
                    existing_row[col] = r[ci]

            self._records.append({
                "row": rownum,
                "asin": str(asin).strip() if asin else "",
                "assetid": str(assetid).strip(),
                "date": date_val,
                "package": package,
                "existing_sha1": existing_sha1,
                "existing_row": existing_row,
            })
        wb.close()
        return self._records

    def records(self):
        return self._records

    @staticmethod
    def default_output_for(input_path):
        p = Path(input_path)
        return str(p.with_name(f"{p.stem}_results{p.suffix or '.xlsx'}"))

    @staticmethod
    def write_results(rows, output_path):
        """rows: list of dicts keyed by RESULT_COLUMNS."""
        wb = Workbook()
        ws = wb.active
        ws.title = "AROS Details"
        ws.append(RESULT_COLUMNS)
        for cell in ws[1]:
            cell.font = Font(bold=True)

        link_col = RESULT_COLUMNS.index("ALP_Link") + 1

        for r in rows:
            out = []
            for col in RESULT_COLUMNS:
                v = r.get(col, "")
                if col == "date" and isinstance(v, datetime):
                    v = v.strftime("%Y-%m-%d")
                if col == "Version" and isinstance(v, str) and v.isdigit():
                    v = int(v)
                out.append(v if v is not None else "")
            ws.append(out)

            cell = ws.cell(row=ws.max_row, column=link_col)
            val = cell.value
            if isinstance(val, str) and val.lower().startswith("http"):
                cell.hyperlink = val
                cell.style = "Hyperlink"

        widths = [12, 14, 14, 30, 12, 14, 14, 9, 18, 18, 60, 44, 66]
        for i, w in enumerate(widths, start=1):
            ws.column_dimensions[
                ws.cell(row=1, column=i).column_letter
            ].width = w

        # Resilient save: a transient Windows lock (antivirus / search
        # indexer scanning the .xlsx as openpyxl replaces it) can raise
        # PermissionError even when the file is NOT open in Excel. Retry
        # a few times; if it still fails, write to a timestamped fallback
        # so the run never crashes and no collected data is lost.
        #
        # Atomic save: write to a temp file first, then swap it into place.
        # If the run is cancelled (Ctrl+C / window closed) mid-save, only
        # the temp file is left half-written -- the real results file keeps
        # its last complete version instead of becoming a corrupt .xlsx.
        import os as _os
        import time as _time
        _out = Path(output_path)
        tmp_path = str(_out.with_name(f"{_out.stem}.saving{_out.suffix}"))
        last_err = None
        for _attempt in range(5):
            try:
                wb.save(tmp_path)
                _os.replace(tmp_path, output_path)
                return len(rows)
            except PermissionError as e:
                last_err = e
                _time.sleep(1.5)
        # Fallback filename next to the target.
        try:
            from datetime import datetime as _dt
            pth = Path(output_path)
            stamp = _dt.now().strftime("%H%M%S")
            alt = str(pth.with_name(f"{pth.stem}_autosave_{stamp}{pth.suffix}"))
            wb.save(alt)
            print(f"  [warn] could not write {pth.name} (locked); "
                  f"saved to {Path(alt).name} instead.")
            return len(rows)
        except Exception:
            # Give up this save; the next per-row save will try again.
            print(f"  [warn] save failed ({last_err}); will retry next row.")
            return len(rows)
