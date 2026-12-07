@echo off
cd /d "%~dp0"
if "%~1"=="" (
    ".venv\Scripts\python.exe" "%~dp0launcher.py"
) else (
    ".venv\Scripts\python.exe" "%~dp0webcam.py" %*
)
if errorlevel 1 pause
