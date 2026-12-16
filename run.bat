@echo off
rem Starts Certificate Name Placer (runs setup first if needed).
cd /d "%~dp0"
if not exist ".venv\Scripts\pythonw.exe" (
    echo The app is not set up yet - running setup first...
    call setup.bat
    if not exist ".venv\Scripts\pythonw.exe" exit /b 1
)
start "" ".venv\Scripts\pythonw.exe" main.py
