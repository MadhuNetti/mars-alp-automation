@echo off
REM ---------------------------------------------------------------
REM  RSS collect - LOCAL launcher (this machine only).
REM
REM  Uses the repo's existing .venv (already set up) and runs the
REM  RSS collector that lives in mars_alp_endtoend\src. Handy so you
REM  don't have to set up a separate .venv inside that folder.
REM
REM  Just double-click this file: it will ASK for the month and year.
REM  Or pass them directly:
REM     run_rss_collect_local.bat August 2026
REM     run_rss_collect_local.bat 8 2026
REM
REM  Outlook must be open and signed in.
REM ---------------------------------------------------------------

setlocal
cd /d "%~dp0"

".venv\Scripts\python.exe" "mars_alp_endtoend\src\rss_collect_main.py" %*

echo.
echo  Done. Press any key to close.
pause >nul
endlocal
