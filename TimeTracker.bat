@echo off
REM TimeTracker Launcher
set "BASE_DIR=%~dp0"
set "VENV_DIR=%BASE_DIR%.venv"
set "SCRIPT_PATH=%BASE_DIR%time.py"

REM Use pythonw.exe to run without console window, from the repo folder
start "" /D "%BASE_DIR%" "%VENV_DIR%\Scripts\pythonw.exe" "%SCRIPT_PATH%"
