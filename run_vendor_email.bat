@echo off
REM ---------------------------------------------------------------
REM  Vendor Email collector launcher.
REM
REM  For each vendor code, opens the ALP vendor-details page directly
REM  and collects vendor name, contact email, and User List emails
REM  into a results Excel.
REM
REM  Usage:
REM    run_vendor_email.bat "email analysis sept.xlsx"
REM    run_vendor_email.bat "input.xlsx" "output.xlsx"
REM    run_vendor_email.bat "input.xlsx" --limit 10 --log
REM
REM  Split for a team first:
REM    run_vendor_email.bat "email analysis sept.xlsx" --split 5
REM
REM  ALP must be open and signed in.
REM ---------------------------------------------------------------

setlocal
cd /d "%~dp0"

if "%~1"=="" (
    echo.
    echo  Please provide the vendor-code Excel file.
    echo.
    echo  Usage:   run_vendor_email.bat "email analysis sept.xlsx"
    echo.
    pause
    exit /b 1
)

".venv\Scripts\python.exe" "src\vendor_email_main.py" %*

echo.
echo  Done. Press any key to close.
pause >nul
endlocal
