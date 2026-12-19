#requires -Version 5.1
<#
  从 dist\Excel核价助手 生成便携版 ZIP。
  便携版不写注册表、不创建开始菜单项，也不依赖 NSIS 安装器；
  解压后直接运行 Excel核价助手.exe 即可。
#>
$ErrorActionPreference = "Stop"
$project = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $project

$python = Join-Path $project ".venv\Scripts\python.exe"
$version_checker = Join-Path $project "tools\check_version.py"
foreach ($required in @($python, $version_checker)) {
    if (-not (Test-Path $required)) {
        throw "缺少构建依赖：$required"
    }
}
& $python $version_checker
if ($LASTEXITCODE -ne 0) {
    throw "版本号不一致，已中止构建。"
}
$appVersion = (& $python $version_checker --print | Out-String).Trim()
if ($LASTEXITCODE -ne 0 -or $appVersion -notmatch '^\d+\.\d+\.\d+$') {
    throw "无法读取程序版本号（check_version.py --print 输出：'$appVersion'）"
}

$dist = Join-Path $project "dist\Excel核价助手"
$exe = Join-Path $dist "Excel核价助手.exe"
$release = Join-Path $project "release"
$stage = Join-Path $release "Excel核价助手"
$zip = Join-Path $release ("Excel核价助手_便携版_v{0}.zip" -f $appVersion)
$readme = Join-Path $project "README.md"

if (-not (Test-Path $exe)) {
    throw "未找到 $exe。请先运行 build_release.ps1 完成 PyInstaller 打包。"
}

Write-Host "[便携版] 准备目录 …"
if (Test-Path $stage) {
    Remove-Item -Recurse -Force $stage
}
New-Item -ItemType Directory -Force $stage | Out-Null
Copy-Item -Recurse -Force (Join-Path $dist "*") $stage
if (Test-Path $readme) {
    Copy-Item -Force $readme (Join-Path $stage "README.md")
}
# 便携版标记：程序检测到该文件时只提示/下载更新包，不自动替换自身。
[System.IO.File]::WriteAllText(
    (Join-Path $stage "portable.flag"),
    "portable",
    (New-Object System.Text.UTF8Encoding($false))
)

$launcher = @"
@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo ============================================================
echo   Excel核价助手 - 便携版
echo ============================================================
echo.
echo 正在启动，请稍候...
echo 如果界面未响应，请查看同目录 boot.txt 和 logs 文件夹。
echo.
"Excel核价助手.exe"
echo.
echo 程序退出码: %errorlevel%
pause
"@
$launcherPath = Join-Path $stage "启动程序.bat"
[System.IO.File]::WriteAllText($launcherPath, $launcher, (New-Object System.Text.UTF8Encoding($false)))

$guide = @"
Excel核价助手 便携版 v$appVersion
================================

本版本为免安装版：
1. 将整个“Excel核价助手”文件夹解压到任意可写目录；
2. 双击“Excel核价助手.exe”即可使用；
3. 如果启动异常，可双击“启动程序.bat”，窗口会保留错误信息；
4. 启动诊断文件：同目录 boot.txt
5. 运行日志：同目录 logs\app_*.log
6. 诊断包：程序内“运行日志”区域点击“导出诊断包”；
7. 自动更新：便携版不会自动替换自身；检测到新版本后点击“下载新版本”，下载并校验完成后请手动运行安装包。

注意：不要把程序放在只读目录或系统保护目录中。
"@
$guidePath = Join-Path $stage "使用说明.txt"
[System.IO.File]::WriteAllText($guidePath, $guide, (New-Object System.Text.UTF8Encoding($false)))

if (Test-Path $zip) {
    Remove-Item -Force $zip
}
Write-Host "[便携版] 压缩为 ZIP …"
Add-Type -AssemblyName System.IO.Compression.FileSystem
[System.IO.Compression.ZipFile]::CreateFromDirectory(
    $stage,
    $zip,
    [System.IO.Compression.CompressionLevel]::Optimal,
    $true
)

if (-not (Test-Path $zip)) {
    throw "便携版压缩包生成失败：$zip"
}
Write-Host ""
Write-Host "便携版构建完成：$zip"
Get-Item $zip | Select-Object FullName, Length, LastWriteTime
