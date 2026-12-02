# Amazon RSS → MARS → ALP Automation (End-to-End)

A three-stage pipeline that starts from the daily Trend Micro RSS report
emails and ends with fully enriched ALP data:

0. **Collect (RSS)** — scans Outlook for the "Amazon Detection and Bitmap
   Rss Daily Report" emails in a given month and extracts each detection
   (date, sha256, taxonomy, scan/detection previous+now) into an Excel.
   This is the START of the pipeline and produces the `sha256` column the
   next stages need.
1. **MARS** — searches MARS for each SHA256, extracts the package name and
   security/app details, and writes them into the Excel.
2. **ALP** — takes those results, searches ALP by package, matches the
   binary by SHA256, and fills in the ALP result columns.

You can run the whole chain or any stage on its own.

---

## Pipeline at a glance

```
run_rss_collect.bat August 2026   ->  Amazon_RSS_August_2026.xlsx
run.bat "Amazon_RSS_August_2026.xlsx"  ->  MARS (package/security) then ALP
```

---

## Stage 0: Collect from email (RSS)

Outlook must be open and signed in.

```
run_rss_collect.bat August 2026
run_rss_collect.bat 8 2026
run_rss_collect.bat            (prompts for month + year)
```

Scans the Inbox for that month's RSS daily reports and writes
`Amazon_RSS_<Month>_<Year>.xlsx` with columns:
`date, sha256, taxonomy, scan_previous, scan_now, detection_previous, detection_now`.

That file feeds straight into the MARS -> ALP run below.

---

## MARS -> ALP

Automates two steps back-to-back for a batch of SHA256 values:

1. **MARS** — searches MARS for each SHA256, extracts the package name and
   security/app details, and writes them into your Excel.
2. **ALP** — takes those results, searches ALP by package, matches the
   binary by SHA256, and fills in the ALP result columns.

One command runs both phases in sequence (with a manual login pause for
MARS, then for ALP). You can also run either phase on its own.

---

## 1. One-time setup

You need **Python 3.11 or newer** installed, with "Add python.exe to PATH"
ticked during installation (https://www.python.org/downloads/).

Then just **double-click `setup.bat`**. It will:
- create a local Python environment (`.venv`),
- install the dependencies (Playwright + openpyxl),
- install the Chrome driver the tool uses.

Run this once after unzipping. It may take a few minutes.

---

## 2. Running

### Full end-to-end (MARS → ALP)
Drag your Excel file onto **`run.bat`**, or run:

```
run.bat "C:\path\to\yourfile.xlsx"
```

- A browser opens for **MARS** — sign in when prompted; the tool fills the
  Package + security columns and saves `yourfile_populated.xlsx`.
- A browser then opens for **ALP** — sign in when prompted; the tool fills
  the ALP result columns on that same file.
- The final Excel is `yourfile_populated.xlsx`.

### MARS only
```
run_mars_only.bat "C:\path\to\yourfile.xlsx"
```
Searches MARS and writes Package + security/app columns. Does not run ALP.

### ALP only
```
run_alp_only.bat "C:\path\to\yourfile_populated.xlsx"
```
Runs the ALP phase on an already MARS-populated file (useful to resume or
re-run ALP alone).

---

## Input Excel

The input sheet must have a **sha256** column (case-insensitive). The tools
add / fill the remaining columns.

---

## Notes

- **Login is manual and credentials are never stored.** Each phase opens a
  browser and waits for you to sign in, then you press Enter to start.
- **ALP uses a dedicated Chrome profile** (`alp_service_browser_profile`,
  created next to the tool). Your everyday Chrome does not need to be
  closed, and the login is remembered between runs on the same machine.
- **Progress is saved as it goes**, so a run can be resumed by pointing the
  tool at the same output file.
- Keep the output Excel **closed** while the tool is running (Windows locks
  open files).
