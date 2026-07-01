@echo off
REM Double-click this file on Windows to launch the Bank Statement Analyzer.
REM The first run sets up a private Python environment (needs internet);
REM later runs start instantly.

cd /d "%~dp0"

where python >nul 2>&1
if errorlevel 1 (
    echo Python is not installed.
    echo Install Python 3 from https://www.python.org/downloads/
    echo IMPORTANT: tick "Add Python to PATH" during installation.
    echo.
    pause
    exit /b 1
)

if not exist ".venv" (
    echo First-time setup - creating environment and downloading components...
    python -m venv .venv
    if errorlevel 1 ( echo Failed to create environment. & pause & exit /b 1 )
    ".venv\Scripts\python" -m pip install --upgrade pip
    ".venv\Scripts\pip" install -r requirements.txt
    if errorlevel 1 ( echo Failed to install components. & pause & exit /b 1 )
    echo Setup complete.
)

".venv\Scripts\python" app.py
if errorlevel 1 pause
