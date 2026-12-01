@echo off
setlocal
set "SCRIPT_DIR=%~dp0"
for %%I in ("%SCRIPT_DIR%..") do set "ROOT_DIR=%%~fI"
cd /d "%ROOT_DIR%"

where py >nul 2>nul
if %errorlevel%==0 (
    set "PYTHON_BIN=py -3"
) else (
    where python >nul 2>nul
    if %errorlevel%==0 (
        set "PYTHON_BIN=python"
    ) else (
        echo Python 3 is required. Install from https://www.python.org/downloads/
        pause
        exit /b 1
    )
)

if not exist ".venv\Scripts\python.exe" (
    echo [1/4] Creating virtual environment (.venv)...
    %PYTHON_BIN% -m venv .venv
)

echo [2/4] Installing dependencies...
".venv\Scripts\pip.exe" install --quiet -r requirements.txt

echo [3/4] Generating and trusting local HTTPS certificate...
".venv\Scripts\python.exe" -m backend.certs
certutil -addstore -user Root "%ROOT_DIR%\certs\localhost.crt" >nul 2>nul

echo [4/4] Starting SheetStudio HTTPS Add-in server...
echo.
echo ==================================================================
echo   SheetStudio Add-in is ready for Microsoft Excel (Windows)!
echo.
echo   How to load SheetStudio inside Excel Desktop (Windows):
echo   1. Share folder "%ROOT_DIR%\addin" (Right-click -^> Properties -^> Sharing -^> Share)
echo      and copy its network path (e.g. \\%COMPUTERNAME%\addin).
echo   2. In Excel: File -^> Options -^> Trust Center -^> Trust Center Settings
echo      -^> Trusted Add-in Catalogs -^> paste path -^> Add catalog -^> check 'Show in Menu'.
echo   3. Restart Excel -^> Insert -^> My Add-ins -^> SHARED FOLDER -^> SheetStudio!
echo.
echo   OR in Excel Online (fastest, 1 click):
echo      Home -^> Add-ins -^> More Add-ins -^> My Add-ins -^> Upload My Add-in
echo      -^> select: "%ROOT_DIR%\addin\manifest.xml"
echo ==================================================================
echo.

".venv\Scripts\python.exe" app.py --addin
pause
