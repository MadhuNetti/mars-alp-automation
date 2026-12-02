@echo off
REM ---------------------------------------------------------------
REM  One-time setup for the MARS -> ALP Automation tool.
REM
REM  Double-click this file once after unzipping. It creates the
REM  Python environment, installs dependencies, and installs the
REM  Chrome driver the tool needs.
REM ---------------------------------------------------------------

setlocal
cd /d "%~dp0"

echo ==============================================================
echo   MARS -^> ALP Automation : Setup
echo ==============================================================
echo.

REM --- Check Python is available ---
python --version >nul 2>&1
if errorlevel 1 (
    echo  ERROR: Python was not found.
    echo.
    echo  Please install Python 3.11 or newer from:
    echo      https://www.python.org/downloads/
    echo  During install, tick "Add python.exe to PATH".
    echo.
    echo  Then run this setup.bat again.
    echo.
    pause
    exit /b 1
)

echo  [1/3] Creating the virtual environment (.venv)...
python -m venv .venv
if errorlevel 1 (
    echo  ERROR: could not create the virtual environment.
    pause
    exit /b 1
)

echo  [2/3] Installing dependencies...
".venv\Scripts\python.exe" -m pip install --upgrade pip >nul
".venv\Scripts\python.exe" -m pip install -r requirements.txt
if errorlevel 1 (
    echo  ERROR: could not install dependencies.
    pause
    exit /b 1
)

echo  [3/3] Installing the Chrome browser driver...
".venv\Scripts\python.exe" -m playwright install chrome
if errorlevel 1 (
    echo  ERROR: could not install the Chrome driver.
    pause
    exit /b 1
)

echo.
echo ==============================================================
echo   Setup complete.
echo.
echo   To run the tool, drag your Excel file onto run.bat
echo   (or:  run.bat "C:\path\to\yourfile.xlsx")
echo ==============================================================
echo.
pause
endlocal
