@echo off
title Mondelez South - 1-Click Live Dashboard Update
cd /d "%~dp0"

echo ============================================================
echo   Mondelez South Region - 1-Click Automated Live Refresh
echo   Clock Auto-Detection:
echo     - Before 1:00 PM : Morning (All India + Sales + EWB + WH)
echo     - 1:00 PM - 5 PM : Afternoon (Sales + EWB)
echo     - After 5:00 PM  : Evening (Sales + EWB)
echo ============================================================
echo.

python mondelez_live_pipeline.py --schedule auto
if %ERRORLEVEL% NEQ 0 (
    echo.
    echo [ERROR] Pipeline failed with exit code %ERRORLEVEL%.
    echo Please check SAP GUI / Outlook Classic / Excel and try again.
    pause
    exit /b %ERRORLEVEL%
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
timeout /t 4 /nobreak >nul
