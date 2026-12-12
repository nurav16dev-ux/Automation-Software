@echo off
cd /d "%~dp0"
set "PY=.runtime\Scripts\python.exe"
"%PY%" manage_users.py
pause
