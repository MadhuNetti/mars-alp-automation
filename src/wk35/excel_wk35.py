"""
WK35 Excel loader + results writer.

Input sheet (e.g. 'week35(aug23-29).xlsx', Sheet1) carries many columns;
this tool only needs: date, asin, assetid.

Output is a NEW workbook with the collected results:
    date | assetid | App_Title | App_Status | Live_ASIN | Test_ASIN
        | Version | ALP_Link | Asset_SHA1 | Asset_SHA256
"""

from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font


RESULT_COLUMNS = [
    "date",
    "asin",
    "assetid",
    "App_Title",
    "App_Status",
    "Live_ASIN",
    "Test_ASIN",
    "Version",
    "ALP_Link",
    "Asset_SHA1",
    "Asset_SHA256",
]


class Wk35Excel:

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
                    f"Column {req!r} not found in {self.input_path.name}."
                )

        ai = idx[self.COL_ASIN]
        ti = idx[self.COL_ASSETID]
        di = idx.get(self.COL_DATE)
        # If this is a previous RESULTS file it already carries the
        # result columns; capture the whole existing row so resolved
        # rows can be preserved verbatim on a resume re-run.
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
            date_val = r[di] if (di is not None and di < len(r)) else None

            existing_sha1 = ""
            if s1i is not None and s1i < len(r) and r[s1i] is not None:
                existing_sha1 = str(r[s1i]).strip()

            # Snapshot any existing result columns present in this file.
            existing_row = {}
            for col in RESULT_COLUMNS:
                ci = idx.get(col.lower())
                if ci is not None and ci < len(r) and r[ci] is not None:
                    existing_row[col] = r[ci]

            self._records.append({
                "row": rownum,
                "asin": str(asin).strip() if asin else "",
                "assetid": str(assetid).strip(),
                "date": date_val if isinstance(date_val, datetime) else None,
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
        """
        rows: list of dicts keyed by RESULT_COLUMNS. Numeric strings for
        Version are written as ints so Excel doesn't flag them as text.
        """
        wb = Workbook()
        ws = wb.active
        ws.title = "WK35 Results"
        ws.append(RESULT_COLUMNS)
        for cell in ws[1]:
            cell.font = Font(bold=True)

        link_col = RESULT_COLUMNS.index("ALP_Link") + 1  # 1-based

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

            # Make the ALP link clickable (only for real URLs; leaves
            # MANUAL_CHECK / blank as plain text).
            cell = ws.cell(row=ws.max_row, column=link_col)
            val = cell.value
            if isinstance(val, str) and val.lower().startswith("http"):
                cell.hyperlink = val
                cell.style = "Hyperlink"

        widths = [12, 14, 14, 30, 12, 14, 14, 9, 60, 44, 66]
        for i, w in enumerate(widths, start=1):
            ws.column_dimensions[
                ws.cell(row=1, column=i).column_letter
            ].width = w

        wb.save(output_path)
        return len(rows)
