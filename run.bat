@echo off
title Event Invite Tracker
echo.
echo  =========================================
echo    Event Invite Tracker -- Starting
echo  =========================================
echo.

if not exist ".venv\Scripts\activate.bat" (
    echo  [ERROR] Virtual environment not found.
    echo  Please run install.bat first.
    echo.
    pause
    exit /b 1
)

if not exist "credentials.json" (
    echo  [ERROR] credentials.json not found.
    echo  See README.md for setup instructions.
    echo.
    pause
    exit /b 1
)

set SHEET_NAME=EventInviteTracker

rem ── Email (Ionos SMTP) ────────────────────────────────────────────────────
set SMTP_HOST=smtp.ionos.com
set SMTP_PORT=587
set SMTP_USER=steven.boylan@mirality.io
set SMTP_PASS=r.WZ#us$19=0ppn-12siancx

echo  Launching app...
echo  Browser will open at http://localhost:8501
echo  Press Ctrl+C to stop.
echo.
call .venv\Scripts\activate.bat
streamlit run app.py --server.headless false --browser.gatherUsageStats false

pause
