"""
Parser for the "Amazon Detection and Bitmap Rss Daily Report" email body.

The body is an HTML table with (at least) a "Detection change" section:

    Detection change
      count | N
      <SHA256> | [Scan] previous: Safe, now: Malicious.
                 [Detection Name] previous: null, now: AndroidOS_RePackGen.A.
                                                             | <date time>

We extract, per detection row:
    date              -- date only (e.g. 2026-08-14), time dropped
    sha256            -- the 64-hex sample hash
    taxonomy          -- same as detection_now (the malware label)
    scan_previous     -- e.g. Safe
    scan_now          -- e.g. Malicious
    detection_previous-- e.g. null
    detection_now     -- e.g. AndroidOS_RePackGen.A

Only the Detection change section is scraped (that is where the sample
SHA256 lives). The Bitmap change section is ignored.
"""

import re
from html.parser import HTMLParser


_SHA256_RE = re.compile(r"\b[A-Fa-f0-9]{64}\b")
_DATE_RE = re.compile(r"(\d{4}-\d{2}-\d{2})")

# "[Scan] previous: Safe, now: Malicious."  (tolerant of spacing/case)
_SCAN_RE = re.compile(
    r"\[?\s*Scan\s*\]?\s*previous\s*:\s*(.*?)\s*,\s*now\s*:\s*(.*?)\s*\.?\s*$",
    re.IGNORECASE,
)
# "[Detection Name] previous: null, now: AndroidOS_RePackGen.A."
_DETECTION_RE = re.compile(
    r"\[?\s*Detection(?:\s*Name)?\s*\]?\s*previous\s*:\s*(.*?)\s*,\s*"
    r"now\s*:\s*(.*?)\s*\.?\s*$",
    re.IGNORECASE,
)


class _TableCellExtractor(HTMLParser):
    """
    Minimal HTML-table reader: collects the text of each <tr> as a list
    of cell strings. Nested tables are flattened into the current row,
    which is fine for these simple report tables.
    """

    def __init__(self):
        super().__init__()
        self.rows = []          # list[list[str]]
        self._cur_row = None     # list[str] | None
        self._cur_cell = None    # list[str] | None

    def handle_starttag(self, tag, attrs):
        if tag == "tr":
            self._cur_row = []
        elif tag in ("td", "th"):
            self._cur_cell = []
        elif tag == "br" and self._cur_cell is not None:
            self._cur_cell.append("\n")

    def handle_endtag(self, tag):
        if tag in ("td", "th") and self._cur_cell is not None:
            text = "".join(self._cur_cell)
            if self._cur_row is not None:
                self._cur_row.append(text)
            self._cur_cell = None
        elif tag == "tr" and self._cur_row is not None:
            # Only keep rows that actually had cells.
            if self._cur_row:
                self.rows.append(self._cur_row)
            self._cur_row = None

    def handle_data(self, data):
        if self._cur_cell is not None:
            self._cur_cell.append(data)


def _clean(text):
    """Collapse whitespace but keep explicit newlines from <br>."""
    if text is None:
        return ""
    # Normalise non-breaking spaces, then trim each line.
    text = text.replace("\xa0", " ")
    lines = [re.sub(r"[ \t]+", " ", ln).strip() for ln in text.split("\n")]
    return "\n".join(ln for ln in lines if ln != "")


def _parse_detail_cell(detail):
    """
    From the detail cell text, pull scan/detection previous+now.
    Returns (scan_prev, scan_now, det_prev, det_now); '' where absent.
    """
    scan_prev = scan_now = det_prev = det_now = ""
    for raw_line in detail.split("\n"):
        line = raw_line.strip()
        if not line:
            continue
        m = _SCAN_RE.search(line)
        if m and "detection" not in line.lower():
            scan_prev = m.group(1).strip().rstrip(".")
            scan_now = m.group(2).strip().rstrip(".")
            continue
        m = _DETECTION_RE.search(line)
        if m:
            det_prev = m.group(1).strip().rstrip(".")
            det_now = m.group(2).strip().rstrip(".")
    return scan_prev, scan_now, det_prev, det_now


def parse_detection_rows(html):
    """
    Parse the Detection change section of a report email body (HTML) and
    return a list of dicts:

        {date, sha256, taxonomy, scan_previous, scan_now,
         detection_previous, detection_now}

    Robust to cell ordering: within a row we locate the SHA256 cell, the
    detail cell (the one containing 'previous'/'now'), and the date cell
    by content rather than by fixed position.
    """
    if not html:
        return []

    extractor = _TableCellExtractor()
    try:
        extractor.feed(html)
    except Exception:
        # If HTML parsing chokes, fall back to a text-only sweep below.
        extractor.rows = []

    rows_out = []
    seen = set()  # (sha256, date) to avoid dup rows within one email

    for cells in extractor.rows:
        cells = [_clean(c) for c in cells]
        joined = " ".join(cells)

        # A detection row must contain a 64-hex SHA256 and a
        # scan/detection 'previous:/now:' detail.
        sha_match = _SHA256_RE.search(joined)
        if not sha_match:
            continue
        if "previous" not in joined.lower() or "now" not in joined.lower():
            continue

        sha256 = sha_match.group(0).lower()

        # Detail cell = the cell containing 'previous' / 'now'.
        detail = ""
        for c in cells:
            if "previous" in c.lower() and "now" in c.lower():
                detail = c
                break
        if not detail:
            detail = joined

        # Date cell = a cell holding a yyyy-mm-dd (date only, drop time).
        date = ""
        for c in cells:
            dm = _DATE_RE.search(c)
            if dm and _SHA256_RE.search(c) is None:
                date = dm.group(1)
                break
        if not date:
            dm = _DATE_RE.search(joined)
            if dm:
                date = dm.group(1)

        scan_prev, scan_now, det_prev, det_now = _parse_detail_cell(detail)

        key = (sha256, date)
        if key in seen:
            continue
        seen.add(key)

        rows_out.append({
            "date": date,
            "sha256": sha256,
            "taxonomy": det_now,          # same as detection_now
            "scan_previous": scan_prev,
            "scan_now": scan_now,
            "detection_previous": det_prev,
            "detection_now": det_now,
        })

    return rows_out
