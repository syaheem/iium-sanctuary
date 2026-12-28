@echo off
setlocal EnableExtensions
title IIUM Sanctuary — Personal Academic Hub
cd /d "%~dp0"

echo.
echo   ========================================================
echo     IIUM Sanctuary  ^|  100%% Local Academic Command Center
echo     No API keys, no cloud accounts, no Antigravity needed.
echo   ========================================================
echo.

REM 1. Find Python 3
set "PY_CMD="
where py >nul 2>nul && (py -3 --version >nul 2>nul && set "PY_CMD=py -3")
if not defined PY_CMD (
    where python >nul 2>nul && (python -c "import sys; sys.exit(0 if sys.version_info >= (3,10) else 1)" >nul 2>nul && set "PY_CMD=python")
)
if not defined PY_CMD (
    echo   [!] Python 3.10+ was not found on your computer.
    echo.
    echo   Please install it once in 2 minutes:
    echo     1. Go to  https://www.python.org/downloads/
    echo     2. Click the yellow "Download Python" button.
    echo     3. IMPORTANT: Tick "Add Python to PATH" at the bottom!
    echo     4. Click Install Now, then double-click START_HERE.bat again.
    echo.
    pause
    exit /b 1
)

REM 2. Create local virtual environment once
if not exist ".venv\Scripts\python.exe" (
    echo   [*] First-time setup: creating local environment (.venv)...
    %PY_CMD% -m venv .venv
    if errorlevel 1 (
        echo   [!] Failed to create .venv. Please check Python installation.
        pause
        exit /b 1
    )
)

REM 3. Install Python packages once (or when requirements.txt changes)
if not exist ".venv\.deps_installed" (
    echo   [*] Installing required helper packages (takes ~20-40 seconds once)...
    ".venv\Scripts\python.exe" -m pip install --upgrade pip --quiet
    ".venv\Scripts\python.exe" -m pip install -r requirements.txt --quiet
    if errorlevel 1 (
        echo   [!] Package installation had an error. Check your internet connection and retry.
        pause
        exit /b 1
    )
    echo ok> ".venv\.deps_installed"
)

echo   [*] Starting IIUM Sanctuary at http://127.0.0.1:8765
echo   [*] Keep this window open while using the dashboard (Ctrl+C to stop).
echo.
".venv\Scripts\python.exe" app.py --serve
pause
