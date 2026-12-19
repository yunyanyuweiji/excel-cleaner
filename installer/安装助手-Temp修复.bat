@echo off
setlocal
cd /d "%~dp0"

rem Use a writable temp folder next to this helper, then launch the NSIS installer.
rem This works around a broken/locked/invalid %TEMP% without admin rights.
set "TEMP=%~dp0_temp"
set "TMP=%TEMP%"
if not exist "%TEMP%" mkdir "%TEMP%"

echo ============================================================
echo   Excel Cleaner Assistant - Installer Temp Fix
echo   TEMP = %TEMP%
echo ============================================================
echo.

set "INSTALLER="
rem Pick the newest installer in this folder (names look like *_v<x.y.z>.exe).
for /f "delims=" %%F in ('dir /b /o-d /a-d "*_v*.exe" 2^>nul') do if not defined INSTALLER set "INSTALLER=%%~fF"
if not defined INSTALLER (
    echo Installer not found. Put this .bat next to an installer named *_v*.exe.
    pause
    exit /b 1
)

start "" "%INSTALLER%" %*
exit /b 0
