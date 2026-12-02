@echo off
REM ---------------------------------------------------------------
REM  WK35 collector launcher.
REM
REM  For each row (date + asin + assetid), searches ALP by ASIN,
REM  descends versions within a date window, finds the assetid in the
REM  Certification Workflow / Binary Files tab, and collects the
REM  asset SHA1/SHA256 + General Information into a new results Excel.
REM
REM  Usage:
REM    run_wk35.bat "FILES\week35(aug23-29).xlsx"
REM    run_wk35.bat "input.xlsx" "output.xlsx"
REM
REM  ALP must be open and signed in.
REM ---------------------------------------------------------------

setlocal
cd /d "%~dp0"

if "%~1"=="" (
    echo.
    echo  Please provide the WK35 Excel file.
    echo.
    echo  Usage:   run_wk35.bat "FILES\week35(aug23-29).xlsx"
    echo.
    pause
    exit /b 1
)

".venv\Scripts\python.exe" "src\wk35_main.py" %*

echo.
echo  Done. Press any key to close.
pause >nul
endlocal
