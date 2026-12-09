@echo off
cd /d "%~dp0"
start "" pythonw "OSManager.py"
if errorlevel 1 (
  echo Tentando com python...
  python "OSManager.py"
  pause
)
