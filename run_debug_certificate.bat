@echo off
REM ---------------------------------------------------------------
REM  Debug Certificate collector launcher.
REM
REM  For each row (package + sha256 + optional App Name), searches ALP
REM  by package, opens the matching app, finds the binary whose
REM  Malware Detection Results "Asset SHA256" equals the Excel sha256
REM  (descending versions as needed), reads the ESET Scan Result
REM  "Result Details" JSON and collects signingCertificateIssuer +
REM  signingCertificateSubject plus App Name / Live ASIN / Test ASIN /
REM  Version / ALP link into a new results Excel.
REM
REM  Usage:
REM    run_debug_certificate.bat "debug_data_results.xlsx"
REM    run_debug_certificate.bat "input.xlsx" "output.xlsx"
REM
REM  ALP must be open and signed in.
REM ---------------------------------------------------------------

setlocal
cd /d "%~dp0"

if "%~1"=="" (
    echo.
    echo  Please provide the debug-data Excel file.
    echo.
    echo  Usage:   run_debug_certificate.bat "debug_data_results.xlsx"
    echo.
    pause
    exit /b 1
)

".venv\Scripts\python.exe" "src\debug_certificate_main.py" %*

echo.
echo  Done. Press any key to close.
pause >nul
endlocal
