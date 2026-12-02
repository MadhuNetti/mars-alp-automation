@echo off
REM ---------------------------------------------------------------
REM  AROS Details Collection launcher.
REM
REM  For each row of date asin assetid, searches ALP by ASIN and
REM  descends versions using the SECURITY certification workflow START
REM  date vs the row date within +/- 2 days. Checks Manual SECURITY_GROUP
REM  then Automated SECURITY for the assetid; versions with no
REM  workflows fall back to the Binary Files tab, max 3 consecutive.
REM  Collects Asset SHA1/SHA256 + where matched Manual/Automated/
REM  Binary Tab + General Information into a new results Excel.
REM
REM  Usage:
REM    run_aros_details.bat "WEEK37_DATA.xlsx"
REM    run_aros_details.bat "input.xlsx" "output.xlsx"
REM    run_aros_details.bat "input.xlsx" --log
REM
REM  ALP must be open and signed in.
REM ---------------------------------------------------------------

setlocal
cd /d "%~dp0"

if "%~1"=="" (
    echo.
    echo  Please provide the input Excel file with columns date asin assetid.
    echo.
    echo  Usage:   run_aros_details.bat "WEEK37_DATA.xlsx"
    echo.
    pause
    exit /b 1
)

".venv\Scripts\python.exe" "src\aros_details_main.py" %*

echo.
echo  Done. Press any key to close.
pause >nul
endlocal
