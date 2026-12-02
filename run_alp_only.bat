@echo off
REM ---------------------------------------------------------------
REM  ALP-only launcher (runs the ALP flow on an already
REM  MARS-populated Excel; useful to resume or re-run ALP alone).
REM
REM  Usage:
REM    run_alp_only.bat "C:\path\to\yourfile_populated.xlsx"
REM
REM  Or drag the populated Excel file onto this file.
REM ---------------------------------------------------------------

setlocal

REM Always run from the project folder (this .bat's location).
cd /d "%~dp0"

if "%~1"=="" (
    echo.
    echo  Please provide the MARS-populated Excel file.
    echo.
    echo  Usage:   run_alp_only.bat "C:\path\to\yourfile_populated.xlsx"
    echo.
    pause
    exit /b 1
)

".venv\Scripts\python.exe" "src\alp_main.py" %*

echo.
echo  Done. Press any key to close.
pause >nul
endlocal
