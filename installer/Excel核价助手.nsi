Unicode true
SetCompressor zlib
CRCCheck on

!define APP_NAME "Excel核价助手"
!define APP_VERSION "2.6.0"
!define APP_PUBLISHER "Excel核价助手"
!define APP_EXE "Excel核价助手.exe"
!define DIST_DIR "..\dist\Excel核价助手"
!define ICON_FILE "..\assets\app.ico"
!define OUT_FILE "Excel核价助手_安装包_v2.6.0.exe"
!define UNINST_KEY "Software\Microsoft\Windows\CurrentVersion\Uninstall\Excel核价助手"

Name "${APP_NAME}"
Caption "${APP_NAME} ${APP_VERSION} 安装程序"
BrandingText "${APP_NAME} · 本地表格处理工具"
OutFile "${OUT_FILE}"
InstallDir "$LOCALAPPDATA\Programs\${APP_NAME}"
InstallDirRegKey HKCU "${UNINST_KEY}" "InstallLocation"
RequestExecutionLevel user
ShowInstDetails show
ShowUninstDetails show

VIProductVersion "2.6.0.0"
VIAddVersionKey /LANG=2052 "ProductName" "${APP_NAME}"
VIAddVersionKey /LANG=2052 "ProductVersion" "${APP_VERSION}"
VIAddVersionKey /LANG=2052 "FileDescription" "${APP_NAME} 安装程序"
VIAddVersionKey /LANG=2052 "FileVersion" "2.6.0.0"
VIAddVersionKey /LANG=2052 "CompanyName" "${APP_PUBLISHER}"
VIAddVersionKey /LANG=2052 "LegalCopyright" "Copyright © 2026"

!include "LogicLib.nsh"
!include "MUI2.nsh"
!define MUI_ABORTWARNING
!define MUI_ICON "${ICON_FILE}"
!define MUI_UNICON "${ICON_FILE}"
!define MUI_FINISHPAGE_RUN "$INSTDIR\${APP_EXE}"
!define MUI_FINISHPAGE_RUN_TEXT "立即启动 ${APP_NAME}"

!insertmacro MUI_PAGE_WELCOME
!insertmacro MUI_PAGE_DIRECTORY
!insertmacro MUI_PAGE_INSTFILES
!insertmacro MUI_PAGE_FINISH

!insertmacro MUI_UNPAGE_CONFIRM
!insertmacro MUI_UNPAGE_INSTFILES

!insertmacro MUI_LANGUAGE "SimpChinese"

; 某些 Windows 环境的 %TEMP% 被安全软件/组策略指向不存在或不可写的目录，
; NSIS 在解压阶段会直接报 “Error writing temporary file”。$TEMP 是 NSIS
; 的内置变量，脚本无法直接改写；这里在安装开始前做一次真实写测试，失败时
; 给出比原生 NSIS 更清楚的提示，并建议用户改用便携版。
Function .onInit
    SetShellVarContext current

    CreateDirectory "$TEMP"
    ClearErrors
    FileOpen $0 "$TEMP\ExcelCleanerApp-install-check.tmp" w
    IfErrors temp_failed temp_ok

    temp_failed:
        MessageBox MB_ICONSTOP|MB_OK \
            "安装程序无法写入系统临时目录：$\r$\n$TEMP$\r$\n$\r$\n请改用免安装便携版，或把系统 TEMP 指向一个可写目录后重试。"
        Abort

    temp_ok:
        FileWrite $0 "ok"
        FileClose $0
        Delete "$TEMP\ExcelCleanerApp-install-check.tmp"
FunctionEnd

Section "安装 ${APP_NAME}" SecInstall
    SetShellVarContext current
    SetOutPath "$INSTDIR"
    File /r "${DIST_DIR}\*.*"

    WriteUninstaller "$INSTDIR\Uninstall.exe"

    CreateDirectory "$SMPROGRAMS\${APP_NAME}"
    CreateShortcut "$SMPROGRAMS\${APP_NAME}\${APP_NAME}.lnk" "$INSTDIR\${APP_EXE}" "" "$INSTDIR\${APP_EXE}" 0
    CreateShortcut "$SMPROGRAMS\${APP_NAME}\卸载 ${APP_NAME}.lnk" "$INSTDIR\Uninstall.exe"
    CreateShortcut "$DESKTOP\${APP_NAME}.lnk" "$INSTDIR\${APP_EXE}" "" "$INSTDIR\${APP_EXE}" 0

    WriteRegStr HKCU "${UNINST_KEY}" "DisplayName" "${APP_NAME}"
    WriteRegStr HKCU "${UNINST_KEY}" "DisplayVersion" "${APP_VERSION}"
    WriteRegStr HKCU "${UNINST_KEY}" "Publisher" "${APP_PUBLISHER}"
    WriteRegStr HKCU "${UNINST_KEY}" "DisplayIcon" "$INSTDIR\${APP_EXE}"
    WriteRegStr HKCU "${UNINST_KEY}" "InstallLocation" "$INSTDIR"
    WriteRegStr HKCU "${UNINST_KEY}" "UninstallString" '"$INSTDIR\Uninstall.exe"'
    WriteRegStr HKCU "${UNINST_KEY}" "QuietUninstallString" '"$INSTDIR\Uninstall.exe" /S'
    WriteRegDWORD HKCU "${UNINST_KEY}" "NoModify" 1
    WriteRegDWORD HKCU "${UNINST_KEY}" "NoRepair" 1
SectionEnd

Section "Uninstall"
    SetShellVarContext current
    Delete "$DESKTOP\${APP_NAME}.lnk"
    RMDir /r "$SMPROGRAMS\${APP_NAME}"
    DeleteRegKey HKCU "${UNINST_KEY}"
    RMDir /r "$INSTDIR"
SectionEnd
