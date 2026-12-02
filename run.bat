
@echo off
cd /d "%~dp0"

if not exist ".runtime\Scripts\python.exe" (
    echo Creating Python environment...
    py -m venv .runtime
)

echo Starting project...
".runtime\Scripts\python.exe" hub_api.py

pause
