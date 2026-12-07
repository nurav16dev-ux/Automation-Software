
@echo off
cd /d "%~dp0"

REM Create Python environment if missing
if not exist ".runtime\Scripts\python.exe" (
    echo Creating Python environment...
    py -m venv .runtime
    if errorlevel 1 exit /b 1
)

REM Check if Chrome remote debugging is already running
echo Checking Chrome remote debugging...

powershell -NoProfile -Command "if (Test-NetConnection -ComputerName 127.0.0.1 -Port 9222 -InformationLevel Quiet -WarningAction SilentlyContinue) { exit 0 } else { exit 1 }"

if errorlevel 1 (
    echo Starting Chrome for Playwright...

    REM Headed Chrome, started minimized; the bots keep it minimized and it keeps working in the background.
    start "" /min chrome.exe --start-minimized --disable-background-timer-throttling --disable-backgrounding-occluded-windows --disable-renderer-backgrounding --remote-debugging-port=9222 --user-data-dir="%LOCALAPPDATA%\RupeeBiz\PlaywrightChrome"

    timeout /t 5 /nobreak >nul
) else (
    echo Chrome remote debugging is already running.
)

REM Start RupeeBiz Central Data Hub
echo Starting project...
".runtime\Scripts\python.exe" hub_api.py

pause
