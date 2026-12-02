@echo off
REM =====================================================================
REM  Vendor Email Tool - RUN
REM
REM  Collects vendor name, contact email, and User List emails for every
REM  vendor code in your Excel file, straight from the ALP vendor pages.
REM
REM  Usage (either works):
REM    * Double-click run.bat, then type/drag your Excel file when asked.
REM    * Or from a terminal:
REM        run.bat "my vendor codes.xlsx"
REM        run.bat "my vendor codes.xlsx" "results.xlsx"
REM        run.bat "my vendor codes.xlsx" --log
REM
REM  Your Excel must have a column named:  vendor_code
REM  You must be signed in to ALP in the browser window that opens.
REM =====================================================================

setlocal
cd /d "%~dp0"

if not exist ".venv\Scripts\python.exe" (
    echo.
    echo  [ERROR] The tool is not set up yet on this machine.
    echo          Please run  setup.bat  first ^(one time only^).
    echo.
    pause
    exit /b 1
)

set "INPUT=%~1"
if "%INPUT%"=="" (
    echo.
    set /p INPUT=" Drag your vendor-code Excel file here, then press Enter: "
)

REM strip surrounding quotes a drag-and-drop may add
set INPUT=%INPUT:"=%

if "%INPUT%"=="" (
    echo  No file provided. Exiting.
    pause
    exit /b 1
)

if not exist "%INPUT%" (
    echo  [ERROR] File not found: %INPUT%
    pause
    exit /b 1
)

REM Pass the input plus any extra args (output file, --log, --limit, --split)
shift
set "EXTRA="
:collect
if "%~1"=="" goto run
set EXTRA=%EXTRA% "%~1"
shift
goto collect

:run
".venv\Scripts\python.exe" "src\vendor_email_main.py" "%INPUT%"%EXTRA%

echo.
echo  Done. Press any key to close.
pause >nul
endlocal
