@echo off
chcp 65001 >nul
setlocal EnableExtensions
cd /d "%~dp0"

set "PYTHON=%~dp0.venv\Scripts\python.exe"
if not exist "%PYTHON%" set "PYTHON=python"

echo ============================================================
echo   Excel核价助手 - 启动诊断模式
echo ============================================================
echo   项目目录: %~dp0
echo   Python  : %PYTHON%
echo.
echo 提示：本窗口保留报错信息，程序退出后会 pause，不会一闪而过。
echo       如果界面“未响应”，请把本窗口内容和 boot.txt 发给开发者。
echo ============================================================
echo.

set "PYTHONUNBUFFERED=1"
set "PYTHONFAULTHANDLER=1"

"%PYTHON%" "excel_cleaner_app.py"
set "APP_EXIT=%ERRORLEVEL%"

echo.
echo ============================================================
echo   程序已退出，退出码: %APP_EXIT%
echo ============================================================

if exist "%~dp0boot.txt" (
    echo.
    echo --- boot.txt 最近内容 ---
    type "%~dp0boot.txt"
    echo --- boot.txt 结束 ---
)

if exist "%~dp0logs" (
    echo.
    echo 日志目录: %~dp0logs
    dir /b /o-d "%~dp0logs\app_*.log" 2>nul
)

echo.
pause
exit /b %APP_EXIT%
