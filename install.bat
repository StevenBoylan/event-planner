@echo off
title Event Tracker - Install
echo.
echo  =========================================
echo    Event Invite Tracker -- Setup
echo  =========================================
echo.

python --version >nul 2>&1
if %errorlevel% neq 0 (
    echo  [ERROR] Python not found.
    echo  Install from https://python.org
    echo  Make sure to tick "Add Python to PATH"
    echo.
    pause
    exit /b 1
)

echo  [OK] Python found.
echo.

if not exist ".venv" (
    echo  Creating virtual environment...
    python -m venv .venv
    echo  [OK] Virtual environment created.
) else (
    echo  [OK] Virtual environment already exists.
)

echo.
echo  Installing dependencies...
call .venv\Scripts\activate.bat
python -m pip install --upgrade pip --quiet
pip install -r requirements.txt

echo.
echo  =========================================
echo    Installation complete!
echo.
echo    NEXT: Place credentials.json in this
echo    folder, then run run.bat
echo  =========================================
echo.
pause
