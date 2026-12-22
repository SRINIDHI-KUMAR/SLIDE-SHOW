@echo off
title Mondelez South - 1-Click Live Dashboard Automation
cd /d "%~dp0"

echo ============================================================
echo   Mondelez South Region - 1-Click Live Dashboard Automation
echo   Clock Auto-Detection:
echo     - Before 1:00 PM : Morning - All India + Sales + EWB + WH
echo     - 1:00 PM - 5 PM : Afternoon - Sales + EWB
echo     - After 5:00 PM  : Evening - Sales + EWB
echo ============================================================
echo.

REM Register / verify 3:00 PM and 6:00 PM Windows Task Scheduler jobs
python setup_schedules.py --install --quiet
if %ERRORLEVEL% EQU 0 (
    echo [OK] Verified 3:00 PM and 6:00 PM automated schedules.
) else (
    echo [WARN] Could not auto-register Task Scheduler jobs - check IT policy.
)
echo.

python mondelez_live_pipeline.py --schedule auto
set PIPELINE_RC=%ERRORLEVEL%
if %PIPELINE_RC% NEQ 0 (
    echo.
    echo [ERROR] Pipeline failed with exit code %PIPELINE_RC%.
    echo Prior successful dashboard data has been preserved.
    echo Please check logs\ folder, SAP GUI, Outlook Classic, and try again.
    pause
    exit /b %PIPELINE_RC%
)

copy /Y "index.html" "live_dashboard\index.html" >nul 2>&1

REM Start local web server on port 8090 if not already listening
netstat -ano | findstr ":8090 " | findstr "LISTENING" >nul
if %ERRORLEVEL% NEQ 0 (
    start "Mondelez Dashboard Server" /MIN cmd /c "python -m http.server 8090"
    timeout /t 2 /nobreak >nul
)

start "" "http://localhost:8090"
echo.
echo [SUCCESS] Dashboard updated! Open http://localhost:8090
echo.
pause
