# -*- coding: utf-8 -*-
"""自动更新相关的纯 Python 逻辑（不依赖 PyQt5）。

流程：
1. 启动时读取 GitHub Release 中的 version.json；
2. 发现新版本后，界面显示下载按钮；
3. 下载安装包，校验 SHA256 和大小；
4. 启动一个独立 PowerShell 更新助手，等待当前程序退出后静默安装，
   安装完成后重新启动程序。

便携版由构建脚本放入 ``portable.flag`` 标记，不参与自动替换。
"""

from __future__ import annotations

import hashlib
import json
import os
import re
import subprocess
import sys
import tempfile
import threading
import urllib.parse
import urllib.request
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Callable, Optional

UPDATE_REPO = "yunyanyuweiji/excel-cleaner"
UPDATE_MANIFEST_URL = (
    f"https://github.com/{UPDATE_REPO}/releases/latest/download/version.json"
)
UPDATE_RELEASE_PAGE = f"https://github.com/{UPDATE_REPO}/releases/latest"
PORTABLE_MARKER_NAME = "portable.flag"
MAX_MANIFEST_BYTES = 256 * 1024
MAX_INSTALLER_BYTES = 512 * 1024 * 1024
DOWNLOAD_CHUNK_SIZE = 64 * 1024
USER_AGENT = "ExcelCleanerApp"

_VERSION_RE = re.compile(r"^[vV]?(\d+(?:\.\d+){0,3})$")
_SHA256_RE = re.compile(r"^[0-9a-fA-F]{64}$")
_INSTALLER_NAME_RE = re.compile(r"^[A-Za-z0-9][A-Za-z0-9._-]{0,119}\.exe$", re.IGNORECASE)


class UpdateError(Exception):
    """自动更新过程中的可展示错误。"""


class UpdateCancelled(UpdateError):
    """用户取消下载。"""


@dataclass(frozen=True)
class UpdateInfo:
    current_version: str
    version: str
    installer_name: str
    installer_url: str
    sha256: str
    size: int
    manifest_url: str = UPDATE_MANIFEST_URL
    notes: str = ""
    published_at: str = ""

    def is_newer_than(self, current_version: str) -> bool:
        return is_newer_version(self.version, current_version)


def _version_parts(value: str) -> tuple[int, int, int, int]:
    text = str(value or "").strip()
    match = _VERSION_RE.fullmatch(text)
    if not match:
        raise ValueError(f"版本号格式无效：{value!r}")
    parts = [int(part) for part in match.group(1).split(".")]
    return tuple((parts + [0, 0, 0, 0])[:4])  # type: ignore[return-value]


def normalize_version(value: str) -> str:
    """把 v2.6.0 / v2.6 等版本号规范为 2.6.0 / 2.6.0.0 形式的显示版本。"""
    parts = _version_parts(value)
    numbers = list(parts)
    while len(numbers) > 3 and numbers[-1] == 0:
        numbers.pop()
    return ".".join(str(part) for part in numbers)


def is_newer_version(candidate: str, current: str) -> bool:
    return _version_parts(candidate) > _version_parts(current)


def _validate_update_url(url: str, field: str) -> None:
    if not isinstance(url, str) or not url.strip():
        raise UpdateError(f"{field}为空")
    try:
        parsed = urllib.parse.urlparse(url)
    except ValueError as exc:
        raise UpdateError(f"{field}格式无效") from exc
    if parsed.scheme != "https":
        raise UpdateError(f"{field}必须使用 HTTPS")
    if parsed.username or parsed.password or parsed.port:
        raise UpdateError(f"{field}格式无效")
    if parsed.netloc.lower() not in {"github.com", "www.github.com"}:
        raise UpdateError(f"{field}必须指向 GitHub")
    expected_prefix = f"/{UPDATE_REPO}/releases/download/"
    if not parsed.path.startswith(expected_prefix):
        raise UpdateError(f"{field}不是 {UPDATE_REPO} 的 Release 资源")
    if parsed.fragment:
        raise UpdateError(f"{field}格式无效")


def _validate_installer_name(value: Any) -> str:
    if not isinstance(value, str) or not _INSTALLER_NAME_RE.fullmatch(value):
        raise UpdateError("更新清单中的安装包文件名无效")
    return value


def build_update_info(
    payload: Any,
    current_version: str,
    manifest_url: str = UPDATE_MANIFEST_URL,
) -> Optional[UpdateInfo]:
    """校验 version.json 内容；只有发现更高版本时返回 UpdateInfo。"""
    if not isinstance(payload, dict):
        raise UpdateError("更新清单格式无效：根节点必须是对象")
    schema = payload.get("schema")
    if type(schema) is not int or schema != 1:
        raise UpdateError("更新清单格式无效：不支持的 schema")
    raw_version = payload.get("version")
    if not isinstance(raw_version, str):
        raise UpdateError("更新清单格式无效：缺少版本号")
    try:
        version = normalize_version(raw_version)
        current = normalize_version(current_version)
    except ValueError as exc:
        raise UpdateError(str(exc)) from exc

    installer = payload.get("installer")
    if not isinstance(installer, dict):
        raise UpdateError("更新清单格式无效：缺少 installer")
    name = _validate_installer_name(installer.get("name"))
    url = installer.get("url")
    _validate_update_url(url, "安装包地址")
    sha256 = installer.get("sha256")
    if not isinstance(sha256, str) or not _SHA256_RE.fullmatch(sha256):
        raise UpdateError("更新清单格式无效：SHA256 无效")
    size = installer.get("size")
    if (
        type(size) is not int
        or size <= 0
        or size > MAX_INSTALLER_BYTES
    ):
        raise UpdateError("更新清单格式无效：安装包大小无效")

    notes = payload.get("notes", "")
    if not isinstance(notes, str) or len(notes) > 4000:
        raise UpdateError("更新清单格式无效：更新说明无效")
    published_at = payload.get("published_at", "")
    if not isinstance(published_at, str) or len(published_at) > 64:
        raise UpdateError("更新清单格式无效：发布时间无效")

    if not is_newer_version(version, current):
        return None

    return UpdateInfo(
        current_version=current,
        version=version,
        installer_name=name,
        installer_url=url,
        sha256=sha256.lower(),
        size=size,
        manifest_url=manifest_url,
        notes=notes.strip(),
        published_at=published_at,
    )


def _open_url(url: str, timeout: float):
    request = urllib.request.Request(
        url,
        headers={
            "User-Agent": USER_AGENT,
            "Accept": "application/json, application/octet-stream, */*",
        },
    )
    return urllib.request.urlopen(request, timeout=timeout)


def _read_url(url: str, timeout: float, max_bytes: int) -> bytes:
    parsed = urllib.parse.urlparse(url)
    if parsed.scheme != "https":
        raise UpdateError("更新清单地址必须使用 HTTPS")
    try:
        with _open_url(url, timeout) as response:
            length = response.headers.get("Content-Length")
            if length:
                try:
                    if int(length) > max_bytes:
                        raise UpdateError("更新清单过大")
                except ValueError:
                    pass
            data = response.read(max_bytes + 1)
    except UpdateError:
        raise
    except Exception as exc:
        raise UpdateError(f"无法连接更新服务器：{exc}") from exc
    if len(data) > max_bytes:
        raise UpdateError("更新清单过大")
    return data


def fetch_update_info(
    current_version: str,
    manifest_url: str = UPDATE_MANIFEST_URL,
    timeout: float = 8.0,
) -> Optional[UpdateInfo]:
    """联网读取更新清单；网络失败、格式错误时抛出 UpdateError。"""
    if not isinstance(current_version, str) or not current_version.strip():
        raise UpdateError("当前版本号为空")
    raw = _read_url(manifest_url, timeout, MAX_MANIFEST_BYTES)
    try:
        payload = json.loads(raw.decode("utf-8-sig"))
    except (UnicodeDecodeError, json.JSONDecodeError) as exc:
        raise UpdateError("更新清单不是有效的 JSON") from exc
    return build_update_info(payload, current_version, manifest_url)


def _user_data_dir() -> Path:
    base = os.environ.get("LOCALAPPDATA") or tempfile.gettempdir()
    return Path(base) / "ExcelCleanerApp"


def update_cache_dir() -> Path:
    return _user_data_dir() / "updates"


def update_helper_dir() -> Path:
    """更新助手脚本固定放在当前用户目录，避免 TEMP 不可写或随工作目录漂移。"""
    return _user_data_dir() / "updater-helper"


def _file_matches(path: Path, info: UpdateInfo) -> bool:
    try:
        stat = path.stat()
    except OSError:
        return False
    if not path.is_file() or stat.st_size != info.size:
        return False
    digest = hashlib.sha256()
    try:
        with path.open("rb") as stream:
            for chunk in iter(lambda: stream.read(DOWNLOAD_CHUNK_SIZE), b""):
                digest.update(chunk)
    except OSError:
        return False
    return digest.hexdigest().lower() == info.sha256.lower()


def _emit_progress(progress: Optional[Callable[[int], None]], value: int) -> None:
    if progress is None:
        return
    try:
        progress(max(0, min(100, int(value))))
    except Exception:
        pass


def download_update(
    info: UpdateInfo,
    target_dir: Path,
    progress: Optional[Callable[[int], None]] = None,
    cancel_event: Optional[threading.Event] = None,
    timeout: float = 30.0,
) -> Path:
    """下载安装包到 target_dir，校验大小和 SHA256 后返回路径。

    已存在且校验通过的文件会直接复用，避免重复下载。
    """
    _validate_update_url(info.installer_url, "安装包地址")
    name = _validate_installer_name(info.installer_name)
    target_dir = Path(target_dir)
    target_dir.mkdir(parents=True, exist_ok=True)
    target = target_dir / name

    if cancel_event is not None and cancel_event.is_set():
        raise UpdateCancelled("已取消更新下载")
    if _file_matches(target, info):
        _emit_progress(progress, 100)
        return target

    try:
        temp_handle = tempfile.NamedTemporaryFile(
            mode="wb",
            prefix=f".{name}.",
            suffix=".part",
            dir=str(target_dir),
            delete=False,
        )
    except OSError as exc:
        raise UpdateError(f"无法创建更新缓存文件：{exc}") from exc
    temp_path = Path(temp_handle.name)
    try:
        _emit_progress(progress, 0)
        with temp_handle:
            with _open_url(info.installer_url, timeout) as response:
                digest = hashlib.sha256()
                downloaded = 0
                while True:
                    if cancel_event is not None and cancel_event.is_set():
                        raise UpdateCancelled("已取消更新下载")
                    chunk = response.read(DOWNLOAD_CHUNK_SIZE)
                    if not chunk:
                        break
                    downloaded += len(chunk)
                    if downloaded > info.size:
                        raise UpdateError("更新包大小超过清单声明，已中止")
                    temp_handle.write(chunk)
                    digest.update(chunk)
                    _emit_progress(progress, downloaded * 100 // max(1, info.size))
            temp_handle.flush()
            try:
                os.fsync(temp_handle.fileno())
            except OSError:
                pass
        if downloaded != info.size:
            raise UpdateError(
                f"更新包大小校验失败（期望 {info.size}，实际 {downloaded}）"
            )
        if digest.hexdigest().lower() != info.sha256.lower():
            raise UpdateError("更新包 SHA256 校验失败")
        os.replace(temp_path, target)
        _emit_progress(progress, 100)
        return target
    except UpdateCancelled:
        try:
            temp_path.unlink(missing_ok=True)
        except OSError:
            pass
        raise
    except UpdateError:
        try:
            temp_path.unlink(missing_ok=True)
        except OSError:
            pass
        raise
    except Exception as exc:
        try:
            temp_path.unlink(missing_ok=True)
        except OSError:
            pass
        raise UpdateError(f"下载更新失败：{exc}") from exc


def can_self_update(base_dir: Path, frozen: Optional[bool] = None) -> bool:
    """只有安装版（非便携版、已打包为 exe）才允许自动替换。"""
    if frozen is None:
        frozen = bool(getattr(sys, "frozen", False))
    if not frozen:
        return False
    return not (Path(base_dir) / PORTABLE_MARKER_NAME).exists()


def parse_update_failure_code(argv: list[str]) -> Optional[int]:
    for arg in argv:
        if not isinstance(arg, str) or not arg.startswith("--update-failed="):
            continue
        raw = arg.split("=", 1)[1].strip()
        try:
            return int(raw)
        except ValueError:
            return 1
    return None


_UPDATE_HELPER_SCRIPT = r"""param(
    [Parameter(Mandatory=$true)][int]$ParentPid,
    [Parameter(Mandatory=$true)][string]$Installer,
    [Parameter(Mandatory=$true)][string]$InstallDir,
    [Parameter(Mandatory=$true)][string]$RestartExe,
    [Parameter(Mandatory=$true)][string]$ResultFile
)
$ErrorActionPreference = 'Stop'
function Set-UpdateResult([string]$value) {
    try { Set-Content -LiteralPath $ResultFile -Value $value -Encoding ASCII -Force } catch { }
}
$exitCode = 1
$restartAllowed = $true
try {
    $deadline = (Get-Date).AddSeconds(120)
    while ((Get-Process -Id $ParentPid -ErrorAction SilentlyContinue) -and ((Get-Date) -lt $deadline)) {
        Start-Sleep -Milliseconds 200
    }
    if (Get-Process -Id $ParentPid -ErrorAction SilentlyContinue) {
        $exitCode = 2
        $restartAllowed = $false
        Set-UpdateResult '2'
    } else {
        $arguments = @('/S')
        if (-not [string]::IsNullOrWhiteSpace($InstallDir)) {
            $arguments += ('/D=' + $InstallDir)
        }
        $process = Start-Process -FilePath $Installer -ArgumentList $arguments -Wait -PassThru
        $exitCode = $process.ExitCode
        Set-UpdateResult ([string]$exitCode)
    }
} catch {
    $exitCode = 1
    Set-UpdateResult '1'
} finally {
    if ($restartAllowed -and (Test-Path -LiteralPath $RestartExe)) {
        try {
            if ($exitCode -eq 0) {
                Start-Process -FilePath $RestartExe | Out-Null
            } else {
                Start-Process -FilePath $RestartExe -ArgumentList @("--update-failed=$exitCode") | Out-Null
            }
        } catch { }
    }
}
exit 0
"""


def write_update_helper_script(path: Path) -> Path:
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(_UPDATE_HELPER_SCRIPT, encoding="ascii", newline="\r\n")
    return path


def build_helper_command(
    script_path: Path,
    installer_path: Path,
    install_dir: Path,
    restart_exe: Path,
    result_file: Path,
    parent_pid: Optional[int] = None,
) -> list[str]:
    if os.name != "nt":
        raise UpdateError("自动更新仅支持 Windows")
    return [
        "powershell.exe",
        "-NoLogo",
        "-NoProfile",
        "-NonInteractive",
        "-ExecutionPolicy",
        "Bypass",
        "-WindowStyle",
        "Hidden",
        "-File",
        str(Path(script_path).resolve()),
        "-ParentPid",
        str(os.getpid() if parent_pid is None else int(parent_pid)),
        "-Installer",
        str(Path(installer_path).resolve()),
        "-InstallDir",
        str(Path(install_dir).resolve()),
        "-RestartExe",
        str(Path(restart_exe).resolve()),
        "-ResultFile",
        str(Path(result_file).resolve()),
    ]


def launch_update_helper(
    installer_path: Path,
    install_dir: Path,
    restart_exe: Path,
) -> subprocess.Popen:
    """启动独立更新助手；它先等本进程退出，再静默安装并重启新版本。"""
    if os.name != "nt":
        raise UpdateError("自动更新仅支持 Windows")
    if not Path(installer_path).is_file():
        raise UpdateError("更新安装包不存在，请重新下载")
    helper_dir = update_helper_dir()
    script_path = write_update_helper_script(helper_dir / "apply_update.ps1")
    result_file = helper_dir / "last_result.txt"
    try:
        result_file.unlink(missing_ok=True)
    except OSError:
        pass
    command = build_helper_command(
        script_path,
        Path(installer_path),
        Path(install_dir),
        Path(restart_exe),
        result_file,
    )
    creation_flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    try:
        return subprocess.Popen(
            command,
            cwd=str(helper_dir),
            stdin=subprocess.DEVNULL,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            creationflags=creation_flags,
            close_fds=True,
        )
    except OSError as exc:
        raise UpdateError(f"无法启动更新助手：{exc}") from exc
