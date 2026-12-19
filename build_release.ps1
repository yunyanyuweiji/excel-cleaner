#requires -Version 5.1
<#
  构建 Excel核价助手 的 Windows 安装包。
  依赖：
    .venv 中已安装 requirements.txt 与 requirements-build.txt
    tools\NSIS\nsis-3.11\makensis.exe（项目内便携版）
#>
$ErrorActionPreference = "Stop"
$project = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $project

$python = Join-Path $project ".venv\Scripts\python.exe"
$nsis = Join-Path $project "tools\NSIS\nsis-3.11\makensis.exe"
$icon = Join-Path $project "assets\app.ico"
$version_file = Join-Path $project "installer\version_info.txt"
$script = Join-Path $project "installer\Excel核价助手.nsi"
$version_checker = Join-Path $project "tools\check_version.py"

foreach ($required in @($python, $nsis, $icon, $version_file, $script, $version_checker)) {
    if (-not (Test-Path $required)) {
        throw "缺少构建依赖：$required"
    }
}

Write-Host "[0/3] 校验版本号 …"
& $python $version_checker
if ($LASTEXITCODE -ne 0) {
    throw "版本号不一致，已中止构建。修复后运行 `"$python`" `"$version_checker`" 复查。"
}
$appVersion = (& $python $version_checker --print | Out-String).Trim()
if ($LASTEXITCODE -ne 0 -or $appVersion -notmatch '^\d+\.\d+\.\d+$') {
    throw "无法读取程序版本号（check_version.py --print 输出：'$appVersion'）"
}

Write-Host "[1/3] 清理旧构建 …"
Remove-Item -Recurse -Force (Join-Path $project "build") -ErrorAction SilentlyContinue
Remove-Item -Recurse -Force (Join-Path $project "dist") -ErrorAction SilentlyContinue

Write-Host "[2/3] PyInstaller 打包 …"
$pyinstallerArgs = @(
    "-m", "PyInstaller",
    "--noconfirm", "--clean", "--windowed", "--onedir",
    "--name", "Excel核价助手",
    "--icon", $icon,
    "--add-data", ("{0};assets" -f (Join-Path $project "assets")),
    "--version-file", $version_file,
    "--distpath", (Join-Path $project "dist"),
    "--workpath", (Join-Path $project "build"),
    "--specpath", (Join-Path $project "build"),
    "--exclude-module", "tkinter",
    "--exclude-module", "pandas",
    "--exclude-module", "numpy",
    "--exclude-module", "matplotlib",
    "--exclude-module", "PIL",
    (Join-Path $project "excel_cleaner_app.py")
)
& $python @pyinstallerArgs
if ($LASTEXITCODE -ne 0) {
    throw "PyInstaller 构建失败，退出码 $LASTEXITCODE"
}

Write-Host "[3/3] NSIS 生成安装包 …"
# NSIS 在数据量较大时需要在 TEMP 下创建 mmap；某些环境无法在
# 系统临时目录映射大文件，这里固定使用项目内的临时目录。
$nsisTemp = Join-Path $project "tools\tmp"
New-Item -ItemType Directory -Force $nsisTemp | Out-Null
$oldTemp = $env:TEMP
$oldTmp = $env:TMP
$env:TEMP = $nsisTemp
$env:TMP = $nsisTemp
try {
    & $nsis $script
    if ($LASTEXITCODE -ne 0) {
        throw "NSIS 构建失败，退出码 $LASTEXITCODE"
    }
}
finally {
    $env:TEMP = $oldTemp
    $env:TMP = $oldTmp
}

$installer = Join-Path $project ("installer\Excel核价助手_安装包_v{0}.exe" -f $appVersion)
if (-not (Test-Path $installer)) {
    throw "未找到安装包：$installer"
}
Write-Host ""
Write-Host "安装包构建完成：$installer"
Get-Item $installer | Select-Object FullName, Length, LastWriteTime

# 同时生成免安装便携版，绕过 NSIS/系统临时目录问题。
$portableScript = Join-Path $project "build_portable.ps1"
if (Test-Path $portableScript) {
    Write-Host ""
    Write-Host "[附加] 生成便携版 ZIP …"
    & $portableScript
    if ($LASTEXITCODE -ne 0) {
        throw "便携版构建失败，退出码 $LASTEXITCODE"
    }
}
