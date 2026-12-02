"""
Debug Certificate Excel loader + results writer.

Input sheet (e.g. 'debug_data_results.xlsx') is the MARS-processed
debug-data file. This tool only needs three columns (matched
case-insensitively):

    sha256   -- the binary SHA256 to locate in ALP (may be UPPER/lower)
    Package  -- the app package (ALP search term)
    App_Name -- the app title (used to pick the right result app)

Output is a NEW workbook with the collected results:

    Package | sha256 | App_Name | Live_ASIN | Test_ASIN | Version
        | ALP_Link (clickable) | signingCertificateIssuer
        | signingCertificateSubject

Rows that could not be resolved carry MANUAL_CHECK in the result
columns so they can be re-run later (resume-friendly).
"""

from pathlib import Path

from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font


# Result columns, in output order.
RESULT_COLUMNS = [
    "sha256",
    "Asset_SHA1",
    "App_Name",
    "Package",
    "Live_ASIN",
    "Test_ASIN",
    "Version",
    "App_Status",
    "ALP_Link",
    "signingCertificateIssuer",
    "signingCertificateSubject",
]

# Value written when a row could not be resolved (re-run later).
MANUAL_CHECK = "MANUAL_CHECK"

# Result columns that carry the collected cert / app data. If any of
# these still equals MANUAL_CHECK (or is blank) on a resume run, the row
# is considered unresolved and processed again.
_RESOLVE_MARKERS = (
    "signingCertificateIssuer",
    "signingCertificateSubject",
)


class DebugCertExcel:

    COL_SHA256 = "sha256"
    COL_PACKAGE = "package"
    COL_APP_NAME = "app_name"

    def __init__(self, input_path):
        self.input_path = Path(input_path)
        self._records = []

    def load(self):
        """
        Read the input sheet and return a list of record dicts:

            {
              "row": <1-based sheet row>,
              "package": str,
              "app_name": str,
              "sha256": str (lowercased),
              "existing_row": {result col: value}  # if this is a
                                                    # results file re-run
            }

        Column matching is case-insensitive. 'App_Name' is optional per
        row (blank -> pick the first result app).
        """
        wb = load_workbook(self.input_path, read_only=True, data_only=True)
        ws = wb.active
        rows = ws.iter_rows(min_row=1, values_only=True)
        header = next(rows)

        idx = {}
        for i, name in enumerate(header):
            if name is not None:
                idx[str(name).strip().lower()] = i

        for req in (self.COL_SHA256, self.COL_PACKAGE):
            if req not in idx:
                raise ValueError(
                    f"Column {req!r} not found in {self.input_path.name}. "
                    f"Found columns: {sorted(idx.keys())}"
                )

        si = idx[self.COL_SHA256]
        pi = idx[self.COL_PACKAGE]
        ni = idx.get(self.COL_APP_NAME)

        rownum = 1
        for r in rows:
            rownum += 1
            if not r or all(c is None for c in r):
                continue

            sha = r[si] if si < len(r) else None
            pkg = r[pi] if pi < len(r) else None

            # The MARS step leaves rows without a sha256 (unfilled);
            # those are ignored per the task requirements.
            if not sha or not str(sha).strip():
                continue
            if not pkg or not str(pkg).strip():
                continue

            app_name = ""
            if ni is not None and ni < len(r) and r[ni] is not None:
                app_name = str(r[ni]).strip()

            # Snapshot any existing result columns present in this file
            # (so a resolved row can be preserved verbatim on a resume).
            existing_row = {}
            for col in RESULT_COLUMNS:
                ci = idx.get(col.lower())
                if ci is not None and ci < len(r) and r[ci] is not None:
                    existing_row[col] = r[ci]

            self._records.append({
                "row": rownum,
                "package": str(pkg).strip(),
                "app_name": app_name,
                # Store lowercase for reliable SHA256 comparison.
                "sha256": str(sha).strip().lower(),
                "existing_row": existing_row,
            })

        wb.close()
        return self._records

    def records(self):
        return self._records

    @staticmethod
    def is_resolved(existing_row):
        """
        True if a snapshotted result row is already resolved (has real
        cert JSON). Used to skip rows on a resume re-run.

        A row is NOT resolved (so it gets retried) when a cert column is
        blank, MANUAL_CHECK, or NOT_FOUND -- the latter can be a genuine
        "no signing genes" result, but we retry it on a resume in case a
        transient issue (e.g. a dropped connection) caused a bad read.
        Real cert values are JSON objects, so we require a leading '{'.
        """
        if not existing_row:
            return False
        for marker in _RESOLVE_MARKERS:
            val = str(existing_row.get(marker, "")).strip()
            if not val or val in (MANUAL_CHECK, "NOT_FOUND"):
                return False
            # Real cert data is a JSON object.
            if not val.startswith("{"):
                return False
        return True

    @staticmethod
    def default_output_for(input_path):
        """
        Default output path for an input file. The output is ALWAYS a
        distinct, NEW file -- we never write back over the input, so a
        crash-safe save (which runs after every row) can never destroy
        the file being read.

        - Fresh input 'debug_data_results.xlsx' ->
          'debug_data_results_certs.xlsx'.
        - Resuming from any '..._certs*.xlsx' results file ->
          '<name>_resume_<timestamp>.xlsx' (a NEW file; the source stays
          untouched, so a mid-run crash never loses prior results).
        """
        from datetime import datetime
        p = Path(input_path)
        stem = p.stem
        suffix = p.suffix or ".xlsx"
        if "_certs" in stem:
            stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            return str(p.with_name(f"{stem}_resume_{stamp}{suffix}"))
        return str(p.with_name(f"{stem}_certs{suffix}"))

    @staticmethod
    def write_results(rows, output_path):
        """
        rows: list of dicts keyed by RESULT_COLUMNS.

        - Version numeric strings are written as ints so Excel does not
          flag them as text.
        - ALP_Link is written as a clickable hyperlink when it is a real
          URL (starts with http); MANUAL_CHECK / blank stays plain text.
        """
        wb = Workbook()
        ws = wb.active
        ws.title = "Debug Certificates"
        ws.append(RESULT_COLUMNS)
        for cell in ws[1]:
            cell.font = Font(bold=True)

        link_col = RESULT_COLUMNS.index("ALP_Link") + 1  # 1-based

        for r in rows:
            out = []
            for col in RESULT_COLUMNS:
                v = r.get(col, "")
                if col == "Version" and isinstance(v, str) and v.isdigit():
                    v = int(v)
                out.append(v if v is not None else "")
            ws.append(out)

            # Make the ALP link clickable.
            cell = ws.cell(row=ws.max_row, column=link_col)
            val = cell.value
            if isinstance(val, str) and val.lower().startswith("http"):
                cell.hyperlink = val
                cell.style = "Hyperlink"

        widths = [66, 44, 30, 34, 14, 14, 9, 12, 60, 48, 48]
        for i, w in enumerate(widths, start=1):
            ws.column_dimensions[
                ws.cell(row=1, column=i).column_letter
            ].width = w

        # Save defensively: if the target is locked (e.g. open in Excel),
        # DON'T lose the data -- write to a sibling fallback file instead
        # of raising, so a crash-safe per-row save never kills the run.
        try:
            wb.save(output_path)
            return output_path
        except PermissionError:
            from datetime import datetime
            p = Path(output_path)
            stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            fallback = str(p.with_name(f"{p.stem}_locked_{stamp}{p.suffix}"))
            wb.save(fallback)
            print(f"  [warn] {p.name} was locked (open in Excel?); "
                  f"saved to {Path(fallback).name} instead.")
            return fallback
