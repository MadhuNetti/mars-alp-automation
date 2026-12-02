"""
Vendor-email Excel loader + results writer.

Input sheet (active) needs a 'vendor_code' column (case-insensitive).

Output columns:
    vendor_code | vendor_link (clickable) | vendor_name | vendor_email
        | userlist

- vendor_link is the direct ALP vendor-details URL, written as a
  clickable hyperlink.
- userlist is the comma-joined list of emails from the User List tab.

The writer is resume-friendly: a previous results file can be read back
and rows that already carry a real result are skipped on a re-run.
"""

from pathlib import Path

from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font


RESULT_COLUMNS = [
    "vendor_code",
    "vendor_link",
    "vendor_name",
    "vendor_email",
    "userlist",
]

MANUAL_CHECK = "MANUAL_CHECK"

# Result columns that indicate a row was actually processed (for resume).
# A row counts as "done" if it has a vendor_name OR vendor_email OR
# userlist that is a real value (not blank / MANUAL_CHECK), OR an
# explicit NOT_FOUND status in vendor_name.
_DONE_MARKERS = ("vendor_name", "vendor_email", "userlist")


class VendorExcel:

    COL_CODE = "vendor_code"

    def __init__(self, input_path):
        self.input_path = Path(input_path)
        self._records = []

    def load(self):
        """
        Return [{row, vendor_code, existing_row}] for every row with a
        non-empty vendor_code. existing_row snapshots any result columns
        already present (for resume).
        """
        wb = load_workbook(self.input_path, read_only=True, data_only=True)
        ws = wb.active
        rows = ws.iter_rows(min_row=1, values_only=True)
        header = next(rows)

        idx = {}
        for i, name in enumerate(header):
            if name is not None:
                idx[str(name).strip().lower()] = i

        if self.COL_CODE not in idx:
            raise ValueError(
                f"Column {self.COL_CODE!r} not found in "
                f"{self.input_path.name}. Found: {sorted(idx.keys())}"
            )

        ci = idx[self.COL_CODE]

        rownum = 1
        for r in rows:
            rownum += 1
            if not r or all(c is None for c in r):
                continue
            code = r[ci] if ci < len(r) else None
            if not code or not str(code).strip():
                continue

            existing_row = {}
            for col in RESULT_COLUMNS:
                k = idx.get(col.lower())
                if k is not None and k < len(r) and r[k] is not None:
                    existing_row[col] = r[k]

            self._records.append({
                "row": rownum,
                "vendor_code": str(code).strip(),
                "existing_row": existing_row,
            })
        wb.close()
        return self._records

    def records(self):
        return self._records

    @staticmethod
    def is_done(existing_row):
        """True if this snapshotted row already has a real result."""
        if not existing_row:
            return False
        for marker in _DONE_MARKERS:
            v = str(existing_row.get(marker, "")).strip()
            if v and v != MANUAL_CHECK:
                return True
        # Explicit NOT_FOUND recorded in vendor_name counts as done too.
        if str(existing_row.get("vendor_name", "")).strip() == "NOT_FOUND":
            return True
        return False

    @staticmethod
    def default_output_for(input_path):
        p = Path(input_path)
        return str(p.with_name(f"{p.stem}_results{p.suffix or '.xlsx'}"))

    @staticmethod
    def write_results(rows, output_path):
        """
        rows: list of dicts keyed by RESULT_COLUMNS.
        vendor_link is written as a clickable hyperlink when it's a URL.
        """
        wb = Workbook()
        ws = wb.active
        ws.title = "Vendor Emails"
        ws.append(RESULT_COLUMNS)
        for cell in ws[1]:
            cell.font = Font(bold=True)

        link_col = RESULT_COLUMNS.index("vendor_link") + 1

        for r in rows:
            out = [r.get(c, "") if r.get(c) is not None else ""
                   for c in RESULT_COLUMNS]
            ws.append(out)

            cell = ws.cell(row=ws.max_row, column=link_col)
            val = cell.value
            if isinstance(val, str) and val.lower().startswith("http"):
                cell.hyperlink = val
                cell.style = "Hyperlink"

        widths = [20, 64, 32, 34, 50]
        for i, w in enumerate(widths, start=1):
            ws.column_dimensions[
                ws.cell(row=1, column=i).column_letter
            ].width = w

        # Defensive save: if the target is locked (open in Excel), write
        # to a fallback name instead of crashing the run.
        try:
            wb.save(output_path)
            return output_path
        except PermissionError:
            from datetime import datetime
            p = Path(output_path)
            stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            fb = str(p.with_name(f"{p.stem}_locked_{stamp}{p.suffix}"))
            wb.save(fb)
            print(f"  [warn] {p.name} was locked; saved to "
                  f"{Path(fb).name} instead.")
            return fb
