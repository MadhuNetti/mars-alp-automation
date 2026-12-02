@echo off
REM ---------------------------------------------------------------
REM  MARS-only launcher.
REM
REM  Reads an Excel of SHA256 values, searches MARS for each, and
REM  writes the package name + security info + app properties
REM  (App_Name, App_SHA1, App_SHA256, Version_Code) back to Excel.
REM  Does NOT run the ALP flow.
REM
REM  Usage:
REM    run_mars_only.bat "C:\path\to\yourfile.xlsx"
REM    run_mars_only.bat "input.xlsx" "output.xlsx"
REM
REM  Or drag your Excel file onto this file.
REM ---------------------------------------------------------------

setlocal

REM Always run from the project folder (this .bat's location).
cd /d "%~dp0"

if "%~1"=="" (
    echo.
    echo  Please provide the input Excel file.
    echo.
    echo  Usage:   run_mars_only.bat "C:\path\to\yourfile.xlsx"
    echo.
    pause
    exit /b 1
)

".venv\Scripts\python.exe" "src\main.py" %*

echo.
echo  Done. Press any key to close.
pause >nul
endlocal
