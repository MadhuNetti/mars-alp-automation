@echo off
REM =====================================================================
REM  Vendor Email Tool - ONE-TIME SETUP
REM
REM  Run this ONCE on a new machine. It creates a local, self-contained
REM  Python environment next to this file and installs everything the
REM  tool needs. No admin rights required.
REM
REM  After this finishes, use run.bat to collect vendor emails.
REM =====================================================================

setlocal
cd /d "%~dp0"

echo.
echo ============================================================
echo   Vendor Email Tool - Setup
echo ============================================================
echo.

REM --- 1. Find a usable Python ----------------------------------------
REM  Try, in order: the 'py' launcher (3.11, then any 3.x), then
REM  'python' on PATH. Each candidate is verified by actually running
REM  --version, so a broken shim is skipped rather than chosen.
set "PYEXE="

call :try_py "py -3.11"
if not defined PYEXE call :try_py "py -3"
if not defined PYEXE call :try_py "python"
if not defined PYEXE call :try_py "python3"

if not defined PYEXE (
    echo  [ERROR] Python was not found on this machine.
    echo.
    echo  Please install Python 3.11 ^(64-bit^) from:
    echo      https://www.python.org/downloads/release/python-3119/
    echo  During install, TICK "Add python.exe to PATH", then re-run setup.bat
    echo.
    pause
    exit /b 1
)

echo  Using Python: %PYEXE%
%PYEXE% --version
echo.

REM --- 2. Create a local virtual environment (.venv) ------------------
if exist ".venv\Scripts\python.exe" (
    echo  Virtual environment already exists - reusing it.
) else (
    echo  Creating virtual environment ^(.venv^) ...
    %PYEXE% -m venv .venv
    if not exist ".venv\Scripts\python.exe" (
        echo  [ERROR] Failed to create the virtual environment.
        pause
        exit /b 1
    )
)
echo.

set "VENV_PY=.venv\Scripts\python.exe"

REM --- 3. Upgrade pip, install pinned dependencies --------------------
REM  pip upgrade is best-effort: if it fails (proxy/interruption) we
REM  still continue, since the bundled pip can install the deps fine.
echo  Upgrading pip ^(best effort^) ...
"%VENV_PY%" -m pip install --upgrade pip
echo.
echo  Installing dependencies ^(playwright, openpyxl^) ...
"%VENV_PY%" -m pip install -r requirements.txt
if %ERRORLEVEL% neq 0 (
    echo  [ERROR] Dependency installation failed. Check your internet / proxy.
    pause
    exit /b 1
)
echo.

REM --- 4. Install the Playwright browser engine -----------------------
echo  Installing the Playwright browser engine ^(first time only^) ...
"%VENV_PY%" -m playwright install chromium
if %ERRORLEVEL% neq 0 (
    echo  [WARN] Playwright browser install reported a problem.
    echo         The tool uses your installed Google Chrome, so it may still
    echo         work, but if it does not, re-run this setup on a connection
    echo         without a restrictive proxy.
)
echo.

echo ============================================================
echo   Setup complete.
echo.
echo   Next:
echo     1. Put your vendor-code Excel file in this folder.
echo        ^(must have a column named  vendor_code^)
echo     2. Double-click  run.bat  and follow the prompt.
echo ============================================================
echo.
pause
endlocal
goto :eof

REM ---------------------------------------------------------------------
REM  :try_py  "<command>"
REM  Sets PYEXE to the command if it runs and reports a Python version.
REM ---------------------------------------------------------------------
:try_py
if defined PYEXE goto :eof
%~1 --version >nul 2>nul
if %ERRORLEVEL%==0 set "PYEXE=%~1"
goto :eof
