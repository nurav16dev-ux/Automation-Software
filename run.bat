
@echo off
cd /d "%~dp0"

set "PY=.runtime\Scripts\python.exe"

REM A .runtime copied from another PC points at that PC's Python and cannot run.
REM Detect that and rebuild it for this laptop.
if exist "%PY%" (
    "%PY%" -c "import sys" >nul 2>&1
    if errorlevel 1 (
        echo The Python environment was made on another PC. Rebuilding it for this laptop...
        rmdir /s /q ".runtime"
    )
)

REM Create the Python environment if missing.
if not exist "%PY%" (
    echo Creating Python environment...
    py -3 -m venv .runtime 2>nul || python -m venv .runtime
    if not exist "%PY%" (
        echo Python 3 was not found. Install Python 3 from python.org, tick "Add python.exe to PATH", then run this again.
        pause
        exit /b 1
    )
)

REM Install the packages the hub and the bots need (only when requirements.txt changed).
fc /b requirements.txt ".runtime\requirements.installed" >nul 2>&1
if errorlevel 1 (
    echo Installing Python packages. The first time takes a few minutes...
    "%PY%" -m pip install --disable-pip-version-check -q -r requirements.txt
    if errorlevel 1 (
        echo Package installation failed. Check the internet connection and run this again.
        pause
        exit /b 1
    )
    copy /y requirements.txt ".runtime\requirements.installed" >nul
)

REM Check if Chrome remote debugging is already running
echo Checking Chrome remote debugging...

powershell -NoProfile -Command "if (Test-NetConnection -ComputerName 127.0.0.1 -Port 9222 -InformationLevel Quiet -WarningAction SilentlyContinue) { exit 0 } else { exit 1 }"

if errorlevel 1 (
    echo Starting Chrome for Playwright...

    REM Headed Chrome, started minimized; the bots keep it minimized and it keeps working in the background.
    start "" /min chrome.exe --start-minimized --disable-features=HttpsUpgrades,HttpsFirstBalancedModeAutoEnable --disable-background-timer-throttling --disable-backgrounding-occluded-windows --disable-renderer-backgrounding --remote-debugging-port=9222 --user-data-dir="%LOCALAPPDATA%\RupeeBiz\PlaywrightChrome"

    timeout /t 5 /nobreak >nul
) else (
    echo Chrome remote debugging is already running.
)

REM One-time: put a "RupeeBiz Hub" shortcut on this user's Desktop, so the hub
REM can be started by double-clicking it (no VS Code or commands needed).
powershell -NoProfile -Command "$d=[Environment]::GetFolderPath('Desktop'); $l=Join-Path $d 'RupeeBiz Hub.lnk'; if (-not (Test-Path $l)) { $s=(New-Object -ComObject WScript.Shell).CreateShortcut($l); $s.TargetPath='%~f0'; $s.WorkingDirectory='%~dp0'; $s.WindowStyle=7; $s.Description='Start the RupeeBiz Central Data Hub'; $s.Save(); Write-Host 'Desktop shortcut created: RupeeBiz Hub' }"

REM Open the hub in the normal browser once it is up.
start "" /min powershell -NoProfile -WindowStyle Hidden -Command "for ($i=0; $i -lt 60; $i++) { try { Invoke-WebRequest -UseBasicParsing -TimeoutSec 2 'http://127.0.0.1:8770/' | Out-Null; Start-Process 'http://127.0.0.1:8770/'; break } catch { Start-Sleep -Seconds 1 } }"

REM Start RupeeBiz Central Data Hub
echo Starting project...
echo Keep this window open while you use the hub. Closing it stops the hub.
"%PY%" hub_api.py

pause
