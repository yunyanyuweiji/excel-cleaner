@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"

set "PYTHON=python"
where py >nul 2>nul
if not errorlevel 1 set "PYTHON=py -3"

if not exist ".venv\Scripts\python.exe" (
    echo [1/3] Creating virtual environment .venv ...
    %PYTHON% -m venv .venv
    if errorlevel 1 goto :failed
) else (
    echo [1/3] .venv already exists, skipping creation.
)

echo [2/3] Upgrading pip ...
".venv\Scripts\python.exe" -m pip install --upgrade pip
if errorlevel 1 goto :failed

echo [3/3] Installing PyQt5 and openpyxl ...
".venv\Scripts\python.exe" -m pip install -r requirements.txt
if errorlevel 1 goto :failed

echo.
echo Done. Double-click run_app.bat to start the application.
pause
exit /b 0

:failed
echo.
echo [ERROR] Installation failed. Check the network, Python version, and the messages above.
pause
exit /b 1
