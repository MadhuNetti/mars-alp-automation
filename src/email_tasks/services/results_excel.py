"""
Writes Trend Micro result rows to an Excel workbook.

Columns:
    Date | App Name | SHA1 | Verdict | Taxonomy | Safe | Malicious
        | TM_Reachout_ID | SIM_ID
"""

from openpyxl import Workbook
from openpyxl.styles import Font

COLUMNS = [
    "Date",
    "App Name",
    "SHA1",
    "Binary",
    "Verdict",
    "Taxonomy",
    "Safe",
    "Malicious",
    "TM_Reachout_ID",
    "SIM_ID",
]


def write_results(rows, output_path):
    """
    Write `rows` (list of dicts with keys matching the record fields)
    to `output_path`. Returns the number of data rows written.
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "TrendMicro Results"

    ws.append(COLUMNS)
    for cell in ws[1]:
        cell.font = Font(bold=True)

    for r in rows:
        ws.append([
            r.get("date", ""),
            r.get("app_name", ""),
            r.get("sha1", ""),
            r.get("binary", ""),
            r.get("verdict", ""),
            r.get("taxonomy", "") or "NA",
            r.get("safe", ""),
            r.get("malicious", ""),
            r.get("tm_reachout_id", ""),
            r.get("sim_id", ""),
        ])

    # Reasonable column widths.
    widths = [12, 34, 44, 8, 12, 26, 6, 10, 16, 14]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = w

    wb.save(output_path)
    return len(rows)
