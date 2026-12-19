@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"

if not exist ".venv\Scripts\python.exe" (
    echo [ERROR] .venv was not found.
    echo Run install_deps.bat first.
    pause
    exit /b 1
)

echo Starting in debug mode. The console will stay open after the window closes.
echo.
".venv\Scripts\python.exe" "excel_cleaner_app.py"
echo.
echo Application exited with code: %errorlevel%
pause
exit /b 0
