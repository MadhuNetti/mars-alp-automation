"""
Results writer for the Amazon RSS Daily Report collector.

Output columns (in order):
    date, sha256, taxonomy, scan_previous, scan_now,
    detection_previous, detection_now

The 'sha256' column lets this output feed straight into the MARS -> ALP
end-to-end run (run.bat).
"""

from openpyxl import Workbook
from openpyxl.styles import Font


RESULT_COLUMNS = [
    "date",
    "sha256",
    "taxonomy",
    "scan_previous",
    "scan_now",
    "detection_previous",
    "detection_now",
]


def write_results(rows, output_path):
    """
    rows: list of dicts keyed by RESULT_COLUMNS.
    Writes a new workbook and returns the number of rows written.
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "Amazon RSS"
    ws.append(RESULT_COLUMNS)
    for cell in ws[1]:
        cell.font = Font(bold=True)

    for r in rows:
        ws.append([r.get(col, "") if r.get(col) is not None else ""
                   for col in RESULT_COLUMNS])

    widths = [12, 66, 26, 16, 16, 20, 26]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = w

    wb.save(output_path)
    return len(rows)
