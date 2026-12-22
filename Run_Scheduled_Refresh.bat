@echo off
cd /d "%~dp0"
set "SCHED=%~1"
if "%SCHED%"=="" set "SCHED=auto"

if not exist "logs" mkdir "logs"
echo [%DATE% %TIME%] Launching scheduled refresh %SCHED%... >> "logs\scheduler.log"

python mondelez_live_pipeline.py --schedule %SCHED% --no-dialog >> "logs\scheduler.log" 2>&1
set "RC=%ERRORLEVEL%"

if %RC% EQU 0 (
    copy /Y "index.html" "live_dashboard\index.html" >nul 2>&1
    echo [%DATE% %TIME%] Scheduled refresh %SCHED% finished cleanly. >> "logs\scheduler.log"
) else (
    echo [%DATE% %TIME%] Scheduled refresh %SCHED% FAILED with exit code %RC%. Prior data retained. >> "logs\scheduler.log"
)
exit /b %RC%
