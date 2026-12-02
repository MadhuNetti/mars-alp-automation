@echo off
REM ---------------------------------------------------------------
REM  False-Positive SHA1 launcher.
REM
REM  Looks up each row's app in ALP by ASIN, drills into the flagged
REM  version's Security manual workflow, matches the row's assetid,
REM  and writes the Asset SHA1 back into a new 'Asset_SHA1' column.
REM
REM  Usage:
REM    run_fp_only.bat "C:\path\to\WK34- False Positive.xlsx"
REM
REM  Or drag the Excel file onto this file.
REM ---------------------------------------------------------------

setlocal

REM Always run from the project folder (this .bat's location).
cd /d "%~dp0"

if "%~1"=="" (
    echo.
    echo  Please provide the False Positive Excel file.
    echo.
    echo  Usage:   run_fp_only.bat "C:\path\to\WK34- False Positive.xlsx"
    echo.
    pause
    exit /b 1
)

".venv\Scripts\python.exe" "src\fp_main.py" %1

echo.
echo  Done. Press any key to close.
pause >nul
endlocal
