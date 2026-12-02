@echo off
REM ---------------------------------------------------------------
REM  Trend Micro (TrendAI) email-results collector.
REM
REM  Scans your Outlook Inbox for TrendAI result emails in a given
REM  month + year, parses each analysed sample (SAFE / MALICIOUS +
REM  taxonomy), and writes them to an Excel sheet.
REM
REM  Usage:
REM    run_trendmicro.bat September 2026
REM    run_trendmicro.bat 9 2026
REM    run_trendmicro.bat            (prompts for month + year)
REM
REM  Outlook must be open and signed in.
REM ---------------------------------------------------------------

setlocal

REM Always run from the project folder (this .bat's location).
cd /d "%~dp0"

".venv\Scripts\python.exe" "src\trendmicro_main.py" %*

echo.
echo  Done. Press any key to close.
pause >nul
endlocal
