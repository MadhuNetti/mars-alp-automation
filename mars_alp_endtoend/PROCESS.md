# Amazon RSS → MARS → ALP : How the Automation Works

This document explains the full pipeline end to end: what each stage does,
how the data flows between them, how to run it, and how much time it saves
compared with doing the same work by hand.

> **Screenshots:** this doc uses simple diagrams so it renders anywhere.
> To add real screenshots, drop image files into a `docs/` folder next to
> this file and reference them like `![Outlook report](docs/rss_email.png)`.
> Suggested shots: (1) an RSS report email in Outlook, (2) a MARS report
> page, (3) an ALP binary's Malware Detection Results.

---

## 1. The big picture

The pipeline turns a month of security-alert emails into a fully enriched
spreadsheet, with no manual copying between systems.

```
 ┌───────────────────┐     ┌───────────────┐     ┌───────────────────┐
 │  STAGE 0: COLLECT  │     │  STAGE 1: MARS │     │  STAGE 2: ALP      │
 │  (Outlook email)   │ ──▶ │  (per SHA256)  │ ──▶ │  (per package)     │
 │                    │     │                │     │                    │
 │  RSS daily reports │     │  package name  │     │  match binary by   │
 │  → sha256,         │     │  + security /  │     │  SHA256, collect   │
 │    taxonomy, scan  │     │    app details │     │  ASINs, version,   │
 │    change, date    │     │                │     │  ALP link, etc.    │
 └───────────────────┘     └───────────────┘     └───────────────────┘
        │                          │                        │
        ▼                          ▼                        ▼
  Amazon_RSS_<Month>.xlsx   <file>_populated.xlsx    final enriched .xlsx
   (has a `sha256` col)      (Package filled)         (ALP columns filled)
```

Each stage reads the file the previous stage produced. The single shared
key that flows all the way through is the **SHA256**.

---

## 2. Stage 0 — Collect from email (RSS)

**Command:** `run_rss_collect.bat August 2026`
**Reads:** Outlook Inbox (must be open and signed in)
**Writes:** `Amazon_RSS_August_2026.xlsx`

### What it does
1. Connects to the running Outlook desktop app (read-only; nothing is
   modified or deleted).
2. Finds every "Amazon Detection and Bitmap Rss Daily Report" email whose
   **report date in the subject** — e.g. `... Daily Report (2026-08-14)`
   — falls in the month you asked for.
3. Reads each report's HTML table and, from the **Detection change**
   section, pulls one row per detection.
4. De-duplicates by SHA256 (keeps the most recent) and writes the sheet.

### What one detection row looks like in the email

```
 Amazon Rss Daily Report
 ┌─────────────────────────────────────────────────────────────────────┐
 │ Detection change                                                      │
 │   count | 1                                                           │
 │   <SHA256>  | [Scan] previous: Safe, now: Malicious.        | 2026-08-│
 │             | [Detection Name] previous: null,              |  14     │
 │             |   now: AndroidOS_RePackGen.A.                  |         │
 │ Bitmap change                                                         │
 │   count | 0                                                           │
 └─────────────────────────────────────────────────────────────────────┘
```

### Output columns
| column | example | source |
|---|---|---|
| date | 2026-08-14 | date cell (time dropped) |
| sha256 | a210189751f6…b9831 | SHA256 cell |
| taxonomy | AndroidOS_RePackGen.A | = detection "now" |
| scan_previous | Safe | `[Scan] previous:` |
| scan_now | Malicious | `[Scan] now:` |
| detection_previous | null | `[Detection Name] previous:` |
| detection_now | AndroidOS_RePackGen.A | `[Detection Name] now:` |

Only the **Detection change** section is scraped (that is where the sample
SHA256 lives). The **Bitmap change** section is ignored.

---

## 3. Stage 1 — MARS

**Command (as part of the chain):** `run.bat "Amazon_RSS_August_2026.xlsx"`
**Reads:** the RSS sheet (`sha256` column)
**Writes:** `<input>_populated.xlsx`

For each SHA256 the tool searches MARS, opens the report, and fills in:
- **Package** (the app package name — the key ALP needs next)
- **Security_Risk_Level, Detection_Name, Privacy_Risk, Risks**
- **App_Name, App_SHA1, App_SHA256, Version_Code**

You log into MARS once when the browser opens; the tool then processes the
whole batch. Progress is saved after every row, so a run can be resumed.

---

## 4. Stage 2 — ALP

**Command:** runs automatically right after MARS in `run.bat`
**Reads:** the MARS-populated file (Package + SHA256)
**Writes:** the same file, with the ALP result columns filled.

For each app the tool searches ALP by package, opens the app, and finds
the binary whose **Asset SHA256** matches the row's SHA256 (checking the
landed version, then descending versions as needed). On a match it
collects the app's General Information (title, ASINs, version, status,
ALP link).

ALP uses a **dedicated Chrome profile** so your Midway login is remembered
between runs and your everyday Chrome does not need to be closed.

---

## 5. Running it (quick reference)

One-time, after unzipping:

```
setup.bat        (double-click; creates .venv, installs everything)
```

Then, each cycle:

```
run_rss_collect.bat August 2026            (Outlook open + signed in)
run.bat "Amazon_RSS_August_2026.xlsx"      (log into MARS, then ALP)
```

Or run pieces on their own: `run_mars_only.bat`, `run_alp_only.bat`.

**Tips**
- Keep the output Excel **closed** while a stage runs (Windows locks open
  files).
- If a run stops partway (e.g. network drop), re-run it against the output
  file — it skips rows already done and finishes the rest.

---

## 6. Time saved vs doing it manually

The manual process means, for every alert: open the email, copy the
SHA256, search MARS, read the report, copy the package + details, search
ALP, open the app, find the matching binary, copy the ASINs/version/link —
then paste it all into a spreadsheet, row by row.

The numbers below use **measured** automated timings from real runs and a
**conservative estimate** for the manual equivalent (labelled as such).

### Per-record

| step | automated (measured) | manual (estimate) |
|---|---|---|
| Collect one detection from email | ~1 sec | ~1–2 min (find email, copy fields) |
| MARS lookup + copy details | part of batch | ~2–3 min per SHA256 |
| ALP match + collect fields | ~30–45 sec | ~3–5 min per app |

### Observed automated throughput
- **RSS collect:** 31 reports scanned, 19 detections written in **~20 sec**.
- **ALP/debug-style enrichment:** ~**45 sec per row** end to end
  (measured: 233 rows in 2h 53m).

### Example: a month of ~200 records

| | automated | manual (estimate) |
|---|---|---|
| Collect (email → sheet) | seconds | ~3–5 hours |
| MARS + ALP enrichment | ~2.5 hours, unattended | ~20–30 hours |
| **Total** | **~2.5 hours (hands-off)** | **~1–1.5 working days per person** |

> **How to read this:** the automated total is *machine* time — you start
> it and walk away, aside from two logins. The manual total is *hands-on*
> analyst time. So the real saving is not just hours on the clock; it is
> freeing a person from repetitive copy-paste and removing the transcription
> errors that come with it.

*(Estimates for the manual side are conservative and will vary by analyst
and network speed. The automated figures are from actual runs on this
tool.)*

---

## 7. What it does NOT do (limits)

- **Logins are manual** by design — credentials are never stored. You sign
  into MARS and ALP when each browser opens.
- Rows the tool cannot resolve are marked so you can review them:
  a small number may need a manual check (e.g. a SHA256 that does not match
  any ALP binary, or a report with no signing data).
- It reads email **read-only** and never sends or deletes anything.

---

## 8. Files in this folder

```
run_rss_collect.bat   Stage 0: collect detections from Outlook (monthly)
run.bat               Stage 1+2: MARS -> ALP end to end
run_mars_only.bat     MARS phase alone
run_alp_only.bat      ALP phase alone
setup.bat             one-time environment setup
requirements.txt      Python dependencies
README.md             short usage guide
PROCESS.md            this document
src/                  the code (rss, mars, alp, excel + entry points)
```
