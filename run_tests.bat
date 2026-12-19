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

set "QT_QPA_PLATFORM=windows"
".venv\Scripts\python.exe" -m unittest discover -s tests -v
set "TEST_EXIT=%errorlevel%"
echo.
echo Test exit code: %TEST_EXIT%
pause
exit /b %TEST_EXIT%
