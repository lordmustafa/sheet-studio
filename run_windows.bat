@echo off
setlocal
cd /d "%~dp0"

where py >nul 2>nul
if %errorlevel%==0 (
    set "PYTHON_BIN=py -3"
) else (
    where python >nul 2>nul
    if %errorlevel%==0 (
        set "PYTHON_BIN=python"
    ) else (
        echo Python 3 is not installed. Please install Python 3.10+ from https://www.python.org/downloads/
        pause
        exit /b 1
    )
)

if not exist ".venv\Scripts\python.exe" (
    echo Creating virtual environment (.venv)...
    %PYTHON_BIN% -m venv .venv
)

echo Checking Python dependencies...
".venv\Scripts\pip.exe" install --quiet -r requirements.txt

echo Starting SheetStudio...
".venv\Scripts\python.exe" app.py
pause
