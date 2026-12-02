"""
WK34 "False Positive" Excel loader / writer.

Reads the 'TM-False Positive' sheet, exposing the columns the FP tool
needs (asin, assetid, App-Version, date), grouped by ASIN. Writes the
collected Asset SHA1 back into a new 'Asset_SHA1' column.
"""

from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook


class Wk34Excel:

    SHEET_NAME = "TM-False Positive"
    RESULT_COLUMN = "Asset_SHA1"
    RESULT_COLUMN_SHA256 = "Asset_SHA256"

    # Source column headers (exact, as they appear in the file).
    COL_ASIN = "asin"
    COL_ASSETID = "assetid"
    COL_VERSION = "App- Version"   # note the space
    COL_DATE = "date"
    COL_APPNAME = "App Name"
    COL_SHA256 = "sha256"

    def __init__(self, file_path):
        self.file_path = Path(file_path)
        self.workbook = None
        self.sheet = None
        self._headers = {}

    # -----------------------------------------------------------------
    # Load
    # -----------------------------------------------------------------

    def load(self):
        self.workbook = load_workbook(self.file_path)
        if self.SHEET_NAME in self.workbook.sheetnames:
            self.sheet = self.workbook[self.SHEET_NAME]
        else:
            self.sheet = self.workbook.active

        self._headers = {
            cell.value: cell.column
            for cell in self.sheet[1]
            if cell.value is not None
        }

        for required in (self.COL_ASIN, self.COL_ASSETID, self.COL_VERSION):
            if required not in self._headers:
                raise ValueError(
                    f"Column {required!r} not found in {self.SHEET_NAME!r}."
                )

        # Ensure the result columns exist (appended in order).
        for result_col in (self.RESULT_COLUMN, self.RESULT_COLUMN_SHA256):
            if result_col not in self._headers:
                col = self.sheet.max_column + 1
                self.sheet.cell(row=1, column=col, value=result_col)
                self._headers[result_col] = col

    # -----------------------------------------------------------------
    # Read helpers
    # -----------------------------------------------------------------

    def _cell(self, row, name):
        col = self._headers.get(name)
        if col is None:
            return None
        return self.sheet.cell(row=row, column=col).value

    def get_records(self):
        """
        Return one dict per data row:
            {row, asin, assetid, version, date (datetime|None), app_name}
        Only rows with a non-empty ASIN and assetid are returned.
        """
        records = []
        for row in range(2, self.sheet.max_row + 1):
            asin = self._cell(row, self.COL_ASIN)
            assetid = self._cell(row, self.COL_ASSETID)
            if not asin or assetid is None:
                continue

            version_raw = self._cell(row, self.COL_VERSION)
            date_raw = self._cell(row, self.COL_DATE)

            sha256_raw = self._cell(row, self.COL_SHA256)

            records.append({
                "row": row,
                "asin": str(asin).strip(),
                "assetid": str(assetid).strip(),
                "version": self._as_version(version_raw),
                "date": date_raw if isinstance(date_raw, datetime) else None,
                "app_name": str(self._cell(row, self.COL_APPNAME) or "").strip(),
                "sha256": str(sha256_raw).strip().lower() if sha256_raw else "",
            })
        return records

    @staticmethod
    def _as_version(value):
        """Coerce the App-Version cell to an int version number."""
        if value is None:
            return None
        try:
            return int(str(value).strip())
        except (ValueError, TypeError):
            return None

    # -----------------------------------------------------------------
    # Write / resume
    # -----------------------------------------------------------------

    def get_result(self, row):
        """Current value of the Asset_SHA1 cell (str) or '' if empty."""
        v = self._cell(row, self.RESULT_COLUMN)
        return str(v).strip() if v is not None else ""

    def write_result(self, row, sha1, sha256=""):
        """Write the collected Asset_SHA1 and Asset_SHA256 for a row."""
        self.sheet.cell(
            row=row, column=self._headers[self.RESULT_COLUMN], value=sha1
        )
        self.sheet.cell(
            row=row,
            column=self._headers[self.RESULT_COLUMN_SHA256],
            value=sha256,
        )

    def save(self, output_path=None):
        self.workbook.save(output_path or self.file_path)
