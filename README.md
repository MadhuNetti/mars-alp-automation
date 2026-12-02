# MARS → ALP Automation

A Windows desktop tool that automates a two-stage security-review lookup and
records the results into an Excel workbook.

Given a spreadsheet of application binary **SHA256** hashes, the tool:

1. **MARS flow** — searches the Trend Micro **MARS** portal for each hash and
   extracts the app's **package name**.
2. **ALP flow** — searches Amazon's **App Lifecycle Portal (ALP)** for each
   package name, finds the app binary whose SHA256 matches the original hash,
   and records the app's identifying details.

Both flows read from and write to the same Excel file, so the output of MARS
feeds directly into ALP. The operator signs in once to each portal; the tool
then works through the whole batch unattended in the background.

---

## Contents

- [Requirements](#requirements)
- [Setup (one time)](#setup-one-time)
- [Input file format](#input-file-format)
- [How to run](#how-to-run)
- [Output columns](#output-columns)
- [How it works](#how-it-works)
- [Good to know](#good-to-know)
- [Troubleshooting](#troubleshooting)
- [Project structure](#project-structure)
- [Sharing the tool](#sharing-the-tool)

---

## Requirements

- **Windows** with **Google Chrome** installed.
- **Python 3.11 or newer.** During install, tick **"Add python.exe to PATH"**.
- Your own corporate login for both the **MARS** and **ALP** portals.
  - The ALP **"Malware Detection Results"** panel is permission-gated. Your
    ALP account must have the security access that shows it when you browse
    ALP manually, or the confirming SHA256 cannot be read.

---

## Setup (one time)

### Option A — one click (recommended)

Double-click **`setup.bat`**. It creates the Python environment, installs the
dependencies, and installs the Chrome driver. Wait for **"Setup complete"**.

### Option B — manual

From the project folder, in PowerShell:

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe -m playwright install chrome
```

---

## Input file format

The input workbook must have a sheet named **`Sheet1`** with at least a
**`SHA256`** column. A `Taxonomy` column may be present; it is ignored.

| SHA256                              | Taxonomy (optional)   |
|-------------------------------------|-----------------------|
| AD3AF76327AB640DA204900920C54AC...  | AndroidOS_RePackGen.A |

The tool adds its own columns as it runs — you do **not** need to create them:

- `Package`, `Security_Risk_Level`, `Detection_Name`, `Privacy_Risk`, `Risks`
  (from the MARS flow)
- `App_Title`, `Live_ASIN`, `Test_ASIN`, `Match_Version`, `Version_Status`
  (from the ALP flow)

---

## How to run

> **Before running:** close the Excel file in Excel. The tool saves after
> every row and cannot write to a workbook that Excel has locked.

### Easiest — drag and drop

In File Explorer, drag your input Excel file onto **`run.bat`**.

### From the command line

```powershell
run.bat "C:\path\to\yourfile.xlsx"
```

Either way runs the full end-to-end flow:

1. A browser opens on **MARS** — **log in when prompted**, then press Enter.
   The tool fills the `Package` column for every hash.
2. It automatically continues to **ALP** — **log in when prompted**, then
   press Enter. The tool matches each package and fills the ALP columns.
3. It produces **`yourfile_populated.xlsx`** in the same folder as the input.

### Other commands

```powershell
# ALP only, on an already MARS-populated file (also used to resume ALP)
run_alp_only.bat "C:\path\to\yourfile_populated.xlsx"

# Equivalent direct calls
.\.venv\Scripts\python.exe src\run_all.py  "yourfile.xlsx"
.\.venv\Scripts\python.exe src\main.py     "yourfile.xlsx" "yourfile_populated.xlsx"
.\.venv\Scripts\python.exe src\alp_main.py "yourfile_populated.xlsx"
```

---

## Output columns

From the MARS flow:

| Column                | Meaning                                        |
|-----------------------|------------------------------------------------|
| `Package`             | The app's package name.                        |
| `Security_Risk_Level` | Security risk level (e.g. PUA).                |
| `Detection_Name`      | Trend Micro detection name.                    |
| `Privacy_Risk`        | Privacy risk (e.g. Safe, Low).                 |
| `Risks`               | Matched risk patterns (comma-separated).       |

From the ALP flow:

| Column           | Meaning                                                        |
|------------------|----------------------------------------------------------------|
| `App_Title`      | The matched app's title.                                       |
| `Live_ASIN`      | The app's live ASIN.                                           |
| `Test_ASIN`      | The app's test ASIN.                                           |
| `Match_Version`  | The version whose binary matched (or the LIVE version used).   |
| `Version_Status` | That version's status (e.g. LIVE, PENDING).                    |
| `New_SHA256`     | `NA` on an exact match; the LIVE version's binary SHA256 on fallback; `NO_MALWARE` if the LIVE version has no malware result. |
| `ALP_Link`       | Clickable link to the recorded app version in ALP.            |

On an exact SHA256 match, the matched version's details are recorded and
`New_SHA256` is `NA`. If no binary matches, the tool falls back to the app's
published **LIVE** version and records its details plus `New_SHA256`.

Rows the tool cannot resolve automatically are flagged for manual review:

- **`NO_MATCH`** — no binary matched and no published LIVE version was found.
- **`TOO_MANY_RESULTS`** — the search returned too many apps to be a reliable
  single lookup, so it was skipped.
- **`NO_MALWARE_ACCESS`** — the malware-results panel was never visible; check
  ALP access/login.

---

## How it works

**MARS is asynchronous**, so a search can return "no apps found" (still
scanning), "application not found", or a real report. The tool distinguishes
these, retries a hash up to 4 times, and confirms a real report by its
rendered content (not just the URL) before reading the package name.

**ALP identity is confirmed by SHA256**, because one package can map to
several apps, each with multiple binaries and many versions. For each
candidate the tool checks, in order and stopping at the first match:

1. the binary the app opened on,
2. the other binaries of that version,
3. binaries of neighbouring versions (the current version plus nearby ones).

The binary's SHA256 is read from the ALP malware-results panel and compared
against the hash from the spreadsheet. On a match, the tool records the app
title, ASINs, matched version, and version status.

If no binary matches, the tool falls back to the app's **published LIVE
version** (the clean `LIVE` entry, not a beta/test one) and records its
details and binary SHA256.

---

## Good to know

- **Two manual logins.** The tool never stores credentials — a browser opens
  and waits for you to sign in, once for MARS and once for ALP.
- **First ALP run.** ALP uses a dedicated browser profile
  (`alp_service_browser_profile/`) so your login and access persist between
  runs. On the first run, sign in fully (including any device trust).
- **Resume support.** Both flows skip rows that already have a result. If a
  run is interrupted, just run it again to continue where it left off. (To
  re-process a row, clear its result cells first.)
- **Keep the machine awake.** For long runs, set the computer not to sleep
  while plugged in. The screen can turn off; the system must stay on.
- **Progress is saved after every row**, and the tool prints one status line
  per row plus a final summary with total time and per-row average.

---

## Troubleshooting

| Symptom | Fix |
|---|---|
| `setup.bat` says "Python was not found" | Install Python with "Add to PATH" ticked, then run `setup.bat` again. |
| Save / permission error while running | The output Excel is open in Excel. Close it and run again. |
| The malware panel / SHA256 is never found in ALP | Your ALP account may lack the required security access. |
| A run stopped partway | Run it again on the same file — it resumes automatically. |
| Many `NO_MATCH` on one package | Likely an app with many versions beyond the checked window; review manually. |

---

## Project structure

```
mars-alp-automation/
├── run.bat                 # Full end-to-end launcher (drag Excel onto it)
├── run_alp_only.bat        # ALP-only launcher / resume
├── setup.bat               # One-click environment setup
├── requirements.txt        # Pinned Python dependencies
├── README.md
└── src/
    ├── run_all.py          # Orchestrator: MARS then ALP
    ├── main.py             # MARS flow entry point
    ├── alp_main.py         # ALP flow entry point
    ├── excel/handler.py    # Excel read/write
    ├── mars/services/mars_service.py   # MARS browser automation
    └── alp/services/alp_service.py     # ALP browser automation
```

---

## Sharing the tool

When zipping the project to send to someone, **exclude**:

- `.venv/` — the recipient recreates it with `setup.bat`.
- `alp_service_browser_profile/` — contains your personal login/session data.
- `~$*.xlsx` — Excel lock files (present only while a workbook is open).

The recipient unzips, runs `setup.bat` once, then drags their Excel onto
`run.bat`.
