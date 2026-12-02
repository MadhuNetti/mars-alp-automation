@echo off
REM ---------------------------------------------------------------
REM  MARS -> ALP end-to-end launcher.
REM
REM  Usage:
REM    run.bat "C:\path\to\yourfile.xlsx"
REM
REM  Or drag your Excel file onto this run.bat in File Explorer.
REM ---------------------------------------------------------------

setlocal

REM Always run from the project folder (this .bat's location), so the
REM relative paths below work no matter where it is launched from.
cd /d "%~dp0"

if "%~1"=="" (
    echo.
    echo  Please provide the input Excel file.
    echo.
    echo  Usage:   run.bat "C:\path\to\yourfile.xlsx"
    echo  Or drag your Excel file onto run.bat
    echo.
    pause
    exit /b 1
)

REM Run the orchestrator using the project's virtual environment.
".venv\Scripts\python.exe" "src\run_all.py" %1

echo.
echo  Done. Press any key to close.
pause >nul
endlocal
