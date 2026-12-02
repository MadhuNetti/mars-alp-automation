@echo off
REM ---------------------------------------------------------------
REM  Amazon RSS Daily Report collector (start of the pipeline).
REM
REM  Scans Outlook for the "Amazon Detection and Bitmap Rss Daily
REM  Report" emails in a given month and writes the detections
REM  (date, sha256, taxonomy, scan/detection previous+now) to Excel.
REM
REM  The output has a 'sha256' column, so it feeds straight into the
REM  MARS -> ALP run (run.bat).
REM
REM  Usage:
REM    run_rss_collect.bat August 2026
REM    run_rss_collect.bat 8 2026
REM    run_rss_collect.bat            (prompts for month + year)
REM
REM  Outlook must be open and signed in.
REM ---------------------------------------------------------------

setlocal
cd /d "%~dp0"

".venv\Scripts\python.exe" "src\rss_collect_main.py" %*

echo.
echo  Done. Press any key to close.
pause >nul
endlocal
