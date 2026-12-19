# -*- coding: utf-8 -*-
"""
Excel核价助手 —— PyQt5 桌面界面。

用法：
    python excel_cleaner_app.py

界面只负责选择文件、指定导出位置、展示进度和结果；
三轮业务逻辑全部在 excel_cleaner_core.py 中，由后台线程调用，避免卡死 UI。
"""

from __future__ import annotations

import atexit
import ctypes
import json
import logging
import os
import platform
import queue
import sys
import tempfile
import threading
import time
import traceback
import zipfile
from dataclasses import asdict, dataclass, field, is_dataclass
from datetime import datetime
from logging.handlers import QueueHandler, QueueListener
from pathlib import Path
from xml.etree import ElementTree

APP_NAME = "Excel核价助手"
APP_VERSION = "2.6.0"
APP_BASE_DIR = (
    Path(sys.executable).resolve().parent
    if getattr(sys, "frozen", False)
    else Path(__file__).resolve().parent
)
# PyInstaller 会把 --add-data 放进 _MEIPASS；源码运行时资源就在项目目录。
RESOURCE_DIR = Path(getattr(sys, "_MEIPASS", APP_BASE_DIR))
SETTINGS_VERSION = 2
APP_SETTINGS_PATH = (
    Path(os.environ.get("APPDATA") or str(APP_BASE_DIR))
    / "ExcelCleanerApp"
    / "config.json"
)

# ---------------------------------------------------------------------------
# 极早期启动追踪：必须在 import PyQt5 之前执行。
# 不依赖 logging / Qt，只做一次短追加写入；即使日志目录被占用或杀软拦截，
# 也能证明解释器已经进入本文件，并定位卡在高风险 import 之前还是之后。
# ---------------------------------------------------------------------------
BOOT_TRACE_PATH: Path | None = None
_BOOT_TRACE_LOCK = threading.Lock()


def _boot_trace(stage: str, detail: str = "") -> None:
    """把启动阶段直接追加到 boot.txt；任何异常都必须静默，不能影响启动。"""
    global BOOT_TRACE_PATH
    try:
        with _BOOT_TRACE_LOCK:
            if BOOT_TRACE_PATH is None:
                candidates = [
                    APP_BASE_DIR / "boot.txt",
                    Path(os.environ.get("LOCALAPPDATA", tempfile.gettempdir()))
                    / "ExcelCleanerApp"
                    / "boot.txt",
                    Path(tempfile.gettempdir()) / "Excel核价助手_boot.txt",
                ]
                for candidate in candidates:
                    try:
                        candidate.parent.mkdir(parents=True, exist_ok=True)
                        with candidate.open("a", encoding="utf-8") as stream:
                            stream.write(
                                f"{datetime.now():%Y-%m-%d %H:%M:%S.%f} | "
                                f"pid={os.getpid()} | {stage}"
                                f"{(' | ' + detail) if detail else ''}\n"
                            )
                            stream.flush()
                        BOOT_TRACE_PATH = candidate
                        break
                    except OSError:
                        continue
                if BOOT_TRACE_PATH is None:
                    return
                # 首次写入已经在候选文件循环里完成，避免重复写同一行。
                return
            with BOOT_TRACE_PATH.open("a", encoding="utf-8") as stream:
                stream.write(
                    f"{datetime.now():%Y-%m-%d %H:%M:%S.%f} | "
                    f"pid={os.getpid()} | {stage}"
                    f"{(' | ' + detail) if detail else ''}\n"
                )
                stream.flush()
    except Exception:
        # 启动追踪永远不能成为新的故障点。
        pass


_boot_trace("module_loaded", f"python={platform.python_version()}")


def _fatal_message(message: str) -> None:
    """依赖缺失时尽量给出可见提示（pythonw 下也可见）。"""
    print(message, file=sys.stderr)
    if os.name == "nt":
        try:
            ctypes.windll.user32.MessageBoxW(None, message, APP_NAME, 0x10)
        except Exception:
            pass
    raise SystemExit(1)


_boot_trace("before_pyqt_import")
try:
    from PyQt5.QtCore import (
        PYQT_VERSION_STR,
        QT_VERSION_STR,
        QObject,
        QRegularExpression,
        Qt,
        QThread,
        QTimer,
        QUrl,
        pyqtSignal,
        pyqtSlot,
    )
    from PyQt5.QtGui import (
        QColor,
        QDesktopServices,
        QFont,
        QIcon,
        QPainter,
        QPixmap,
        QRegularExpressionValidator,
    )
    from PyQt5.QtWidgets import (
        QApplication,
        QDialog,
        QDoubleSpinBox,
        QFileDialog,
        QFrame,
        QGridLayout,
        QHBoxLayout,
        QLabel,
        QLineEdit,
        QListWidget,
        QListWidgetItem,
        QMainWindow,
        QMessageBox,
        QPlainTextEdit,
        QProgressBar,
        QPushButton,
        QScrollArea,
        QSizePolicy,
        QVBoxLayout,
        QWidget,
    )
except ImportError as exc:  # pragma: no cover - 仅在缺少依赖时触发
    _fatal_message(
        "缺少 PyQt5，界面无法启动。\n\n"
        "请在项目目录中执行：\n"
        "    pip install -r requirements.txt\n\n"
        f"详细信息：{exc}"
    )

_boot_trace("pyqt_imported", f"PyQt={PYQT_VERSION_STR} Qt={QT_VERSION_STR}")

try:
    from excel_cleaner_core import (
        ACCEPT,
        CleanResult,
        CleanerConfig,
        CleanerError,
        HeaderLayout,
        ProcessInterruptedError,
        TARGET_SHEET_NAME,
        ensure_output_writable,
        locate_header_layout,
        process_workbook,
    )
    from excel_updater import (
        UPDATE_RELEASE_PAGE,
        UpdateCancelled,
        UpdateInfo,
        can_self_update,
        download_update,
        fetch_update_info,
        launch_update_helper,
        parse_update_failure_code,
        update_cache_dir,
    )
except ImportError as exc:  # pragma: no cover
    _fatal_message(
        "缺少依赖或核心模块，程序无法启动。\n\n"
        "请在项目目录中执行：\n"
        "    pip install -r requirements.txt\n\n"
        f"详细信息：{exc}"
    )

try:
    from excel_activity_core import (
        ACTIVITY_MAX_ROWS,
        ActivityConfig,
        ActivityError,
        ActivityHeaderError,
        ActivityResult,
        activity_output_stem,
        process_activity_workbook,
        split_activity_workbook,
        validate_activity_headers,
    )
except ImportError as exc:  # pragma: no cover
    _fatal_message(
        "缺少活动助手核心模块，程序无法启动。\n\n"
        f"详细信息：{exc}"
    )

_boot_trace("activity_core_imported")


# ---------------------------------------------------------------------------
# 诊断日志：logs/app_YYYYmmdd_HHMMSS.log
#
# 关键点：业务线程/UI 线程只把日志记录放入内存队列，由单独的日志线程
# 负责落盘。这样即使杀毒软件正在扫描/锁定日志文件，主线程也不会被
# FileHandler.flush() 或系统 IO 卡住。异常退出路径会绕过队列，直接
# 同步写一条 CRITICAL 日志，保证崩溃堆栈一定落盘。
# ---------------------------------------------------------------------------
APP_LOG_DIR: Path | None = None
APP_LOG_FILE: Path | None = None
_LOG_CONFIGURED = False
_EXCEPTION_HOOKS_INSTALLED = False
_LOG_QUEUE: queue.Queue[logging.LogRecord] | None = None
_LOG_LISTENER: QueueListener | None = None
_LOG_FILE_HANDLER: logging.FileHandler | None = None
_SYNC_LOG_LOCK = threading.Lock()
_LOG_FORMATTER = logging.Formatter(
    "%(asctime)s.%(msecs)03d | %(levelname)-8s | %(name)s | %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
)
logger = logging.getLogger("excel_cleaner.ui")


class _FlushFileHandler(logging.FileHandler):
    """每条日志写完后立即 flush，程序卡死时也能保留最后一行。"""

    def emit(self, record: logging.LogRecord) -> None:
        try:
            super().emit(record)
        finally:
            try:
                self.flush()
            except Exception:
                pass


def _usable_log_dir() -> Path:
    """优先项目根目录 logs/；无写权限时回退到用户目录或临时目录。"""
    candidates: list[Path] = [APP_BASE_DIR / "logs"]
    local_appdata = os.environ.get("LOCALAPPDATA")
    if local_appdata:
        candidates.append(Path(local_appdata) / "ExcelCleanerApp" / "logs")
    candidates.append(Path(tempfile.gettempdir()) / "ExcelCleanerApp" / "logs")

    last_error: OSError | None = None
    for candidate in candidates:
        try:
            candidate.mkdir(parents=True, exist_ok=True)
            probe = candidate / f".write-test-{os.getpid()}"
            probe.write_text("ok", encoding="utf-8")
            probe.unlink(missing_ok=True)
            return candidate
        except OSError as exc:
            last_error = exc
    raise OSError(f"无法创建日志目录：{last_error}")


def _new_log_path(log_dir: Path) -> Path:
    """生成带时间戳的日志文件名；同一秒重复启动时追加序号。"""
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    base = log_dir / f"app_{stamp}.log"
    if not base.exists():
        return base
    for index in range(2, 1000):
        candidate = log_dir / f"app_{stamp}_{index}.log"
        if not candidate.exists():
            return candidate
    return log_dir / f"app_{stamp}_{os.getpid()}.log"


def setup_logging() -> Path | None:
    """初始化全局异步日志；重复调用不会重复添加 handler/线程。"""
    global APP_LOG_DIR, APP_LOG_FILE, _LOG_CONFIGURED
    global _LOG_QUEUE, _LOG_LISTENER, _LOG_FILE_HANDLER
    if _LOG_CONFIGURED and APP_LOG_FILE is not None:
        return APP_LOG_FILE

    try:
        log_dir = _usable_log_dir()
        log_path = _new_log_path(log_dir)
        file_handler = _FlushFileHandler(log_path, mode="a", encoding="utf-8")
        file_handler.setLevel(logging.INFO)
        file_handler.setFormatter(_LOG_FORMATTER)

        # 队列本身不做磁盘 IO；真正的写入发生在 QueueListener 的后台线程。
        log_queue: queue.Queue[logging.LogRecord] = queue.Queue()
        queue_handler = QueueHandler(log_queue)
        queue_handler.setLevel(logging.INFO)

        root = logging.getLogger()
        root.setLevel(logging.INFO)
        root.addHandler(queue_handler)
        logging.captureWarnings(True)

        listener = QueueListener(
            log_queue,
            file_handler,
            respect_handler_level=True,
        )
        listener.start()

        APP_LOG_DIR = log_dir
        APP_LOG_FILE = log_path
        _LOG_QUEUE = log_queue
        _LOG_LISTENER = listener
        _LOG_FILE_HANDLER = file_handler
        _LOG_CONFIGURED = True
        atexit.register(_shutdown_logging)

        startup_logger = logging.getLogger("excel_cleaner.startup")
        startup_logger.info("=" * 72)
        startup_logger.info(
            "应用启动 | %s v%s | Python %s | PyQt %s | Qt %s",
            APP_NAME,
            APP_VERSION,
            platform.python_version(),
            PYQT_VERSION_STR,
            QT_VERSION_STR,
        )
        startup_logger.info("日志文件：%s（异步写入）", log_path)
        return log_path
    except Exception as exc:
        print(f"[日志初始化失败] {exc}", file=sys.stderr)
        return None


def _write_log_sync(
    message: str,
    *,
    level: int = logging.CRITICAL,
    logger_name: str = "excel_cleaner.crash",
    exc_info=None,
) -> bool:
    """
    异常退出专用：绕过队列，直接追加并 flush 到当前日志文件。

    仅在 crash/线程异常钩子中使用；正常日志绝不要调用它，否则又会把
    磁盘 IO 拉回主线程。
    """
    if APP_LOG_FILE is None:
        return False
    try:
        record = logging.LogRecord(
            logger_name,
            level,
            __file__,
            0,
            message,
            None,
            exc_info,
        )
        text = _LOG_FORMATTER.format(record)
        with _SYNC_LOG_LOCK:
            with APP_LOG_FILE.open("a", encoding="utf-8") as stream:
                stream.write(text + "\n")
                stream.flush()
        return True
    except Exception:
        return False


def flush_logging_handlers(timeout: float = 3.0) -> None:
    """
    等待队列中的日志全部落盘，并刷新 handler。

    只用于“导出诊断包 / 正常退出 / 崩溃”这些允许短暂等待的时点，
    不用于每条进度日志，避免 UI 线程被磁盘 IO 拖住。
    """
    pending = _LOG_QUEUE
    if pending is not None:
        deadline = time.monotonic() + max(0.0, timeout)
        while not pending.empty() and time.monotonic() < deadline:
            time.sleep(0.005)
        # 给监听线程留出最后一条记录实际写入的时间。
        time.sleep(0.02)
    for handler in logging.getLogger().handlers:
        try:
            handler.flush()
        except Exception:
            pass
    if _LOG_FILE_HANDLER is not None:
        try:
            _LOG_FILE_HANDLER.flush()
        except Exception:
            pass


def _shutdown_logging() -> None:
    """进程退出前尽量写完队列；失败也绝不能影响退出。"""
    global _LOG_LISTENER
    try:
        flush_logging_handlers(timeout=2.0)
    except Exception:
        pass
    listener = _LOG_LISTENER
    if listener is not None:
        try:
            listener.stop()
        except Exception:
            pass
        _LOG_LISTENER = None


def latest_log_file() -> Path | None:
    """返回当前日志；若当前日志不存在，则按修改时间找 logs/ 下最新日志。"""
    if APP_LOG_FILE is not None and APP_LOG_FILE.exists():
        return APP_LOG_FILE
    if APP_LOG_DIR is None or not APP_LOG_DIR.exists():
        return None
    files = sorted(
        APP_LOG_DIR.glob("app_*.log"),
        key=lambda item: item.stat().st_mtime,
        reverse=True,
    )
    return files[0] if files else None


def _find_config_file() -> Path | None:
    """查找项目根目录或当前工作目录下的 config.json。"""
    seen: set[Path] = set()
    for candidate in (APP_BASE_DIR / "config.json", Path.cwd() / "config.json"):
        try:
            resolved = candidate.resolve()
        except OSError:
            resolved = candidate
        if resolved in seen:
            continue
        seen.add(resolved)
        if candidate.is_file():
            return candidate
    return None


def _openpyxl_version() -> str:
    try:
        import openpyxl

        return str(getattr(openpyxl, "__version__", "未知"))
    except Exception:
        return "未知"


def _environment_text() -> str:
    """收集诊断所需的系统环境信息。"""
    windows_version = " ".join(part for part in platform.win32_ver() if part)
    log_path = latest_log_file()
    lines = [
        "Excel核价助手 - 诊断环境信息",
        "=" * 52,
        f"生成时间：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
        f"程序版本：{APP_VERSION}",
        f"Python：{platform.python_version()} ({sys.executable})",
        f"操作系统：{platform.platform()}",
        f"Windows：{windows_version or '非 Windows 或无法读取'}",
        f"系统架构：{platform.machine()}",
        f"处理器：{platform.processor() or '未知'}",
        f"PyQt5：{PYQT_VERSION_STR}",
        f"Qt：{QT_VERSION_STR}",
        f"openpyxl：{_openpyxl_version()}",
        f"程序目录：{APP_BASE_DIR}",
        f"当前工作目录：{Path.cwd()}",
        f"运行模式：{'打包程序' if getattr(sys, 'frozen', False) else 'Python 源码'}",
        f"日志文件：{log_path or '未生成'}",
        f"启动追踪：{BOOT_TRACE_PATH or '未生成'}",
    ]
    return "\n".join(lines) + "\n"


def build_diagnostic_bundle(
    destination: str | os.PathLike,
    *,
    log_file: str | os.PathLike | None = None,
    current_config: object | None = None,
) -> Path:
    """
    生成诊断 zip：最新日志 + 可选 config.json + 当前界面配置 + 环境信息。
    先写 .part 临时文件再原子替换，避免留下半个压缩包。
    """
    target = Path(destination).expanduser()
    if not target.parent.exists():
        raise FileNotFoundError(f"保存文件夹不存在：{target.parent}")
    if target.exists() and target.is_dir():
        raise IsADirectoryError(f"保存路径是文件夹：{target}")

    selected_log = Path(log_file) if log_file is not None else latest_log_file()
    config_file = _find_config_file()
    temp_path = target.with_name(target.name + ".part")

    flush_logging_handlers()
    try:
        with zipfile.ZipFile(temp_path, "w", compression=zipfile.ZIP_DEFLATED) as archive:
            archive.writestr("environment.txt", _environment_text())
            if selected_log is not None and selected_log.exists():
                archive.write(selected_log, arcname=f"logs/{selected_log.name}")
            if BOOT_TRACE_PATH is not None and BOOT_TRACE_PATH.exists():
                archive.write(BOOT_TRACE_PATH, arcname="boot.txt")
            if config_file is not None:
                archive.write(config_file, arcname="config.json")
            if current_config is not None:
                try:
                    if is_dataclass(current_config):
                        config_data = asdict(current_config)
                    else:
                        config_data = dict(current_config)  # type: ignore[arg-type]
                except Exception:
                    config_data = {"repr": repr(current_config)}
                archive.writestr(
                    "current_config.json",
                    json.dumps(config_data, ensure_ascii=False, indent=2),
                )
        os.replace(str(temp_path), str(target))
        return target
    finally:
        try:
            temp_path.unlink(missing_ok=True)
        except OSError:
            pass


def handle_uncaught_exception(exc_type, exc_value, exc_tb) -> None:
    """sys.excepthook：把未捕获异常堆栈写进日志，再交给原处理器显示。"""
    if issubclass(exc_type, KeyboardInterrupt):
        sys.__excepthook__(exc_type, exc_value, exc_tb)
        return
    # 先等队列排空，再同步写 CRITICAL；即使日志线程已被杀软卡住，
    # 崩溃堆栈仍会通过 _write_log_sync 直接落盘。
    flush_logging_handlers(timeout=1.5)
    _write_log_sync(
        "未捕获异常，程序即将退出",
        exc_info=(exc_type, exc_value, exc_tb),
    )
    try:
        sys.__excepthook__(exc_type, exc_value, exc_tb)
    except Exception:
        pass


def _handle_thread_exception(args: threading.ExceptHookArgs) -> None:
    if issubclass(args.exc_type, SystemExit):
        return
    thread_name = args.thread.name if args.thread is not None else "未知线程"
    _write_log_sync(
        f"后台线程未捕获异常：{thread_name}",
        exc_info=(args.exc_type, args.exc_value, args.exc_traceback),
    )


def install_exception_hooks() -> None:
    """安装全局异常钩子；重复调用不会重复安装。"""
    global _EXCEPTION_HOOKS_INSTALLED
    if _EXCEPTION_HOOKS_INSTALLED:
        return
    sys.excepthook = handle_uncaught_exception
    if hasattr(threading, "excepthook"):
        threading.excepthook = _handle_thread_exception
    _EXCEPTION_HOOKS_INSTALLED = True
    logger.info("全局异常捕获已启用")


# ---------------------------------------------------------------------------
# 视觉常量
# ---------------------------------------------------------------------------
ACCENT = "#2563EB"
ACCENT_DARK = "#1D4ED8"
ACCENT_PALE = "#EAF2FF"
PAGE_BG = "#F3F7FE"
CARD_BORDER = "#E1EAF8"
TEXT_MAIN = "#10213F"
TEXT_MUTED = "#64748B"
DANGER = "#C2413A"
WARNING = "#A4610A"

STYLE_SHEET = """
QWidget {
    font-family: "Microsoft YaHei UI", "Segoe UI", sans-serif;
    font-size: 12px;
    color: #10213F;
}
QMainWindow, QWidget#Page {
    background: #F3F7FE;
}
QScrollArea {
    border: none;
    background: transparent;
}
QScrollArea > QWidget > QWidget {
    background: transparent;
}
QFrame#Card {
    background: #FFFFFF;
    border: 1px solid #E1EAF8;
    border-radius: 18px;
}
QLabel#AppTitle {
    font-size: 24px;
    font-weight: 700;
    color: #0B1B36;
}
QLabel#AppSubtitle {
    font-size: 12px;
    color: #64748B;
}
QLabel#PrivacyBadge {
    background: #EAF2FF;
    color: #1D4ED8;
    border: 1px solid #C9DCF8;
    border-radius: 12px;
    padding: 5px 11px;
    font-size: 11px;
}
QLabel#Eyebrow {
    color: #2563EB;
    font-size: 10px;
    font-weight: 700;
}
QLabel#CardTitle {
    font-size: 18px;
    font-weight: 700;
    color: #10213F;
}
QLabel#CardSubtitle {
    color: #64748B;
    font-size: 11px;
}
QFrame#DropZone {
    background: #F8FBFF;
    border: 2px dashed #B7CDF1;
    border-radius: 13px;
}
QFrame#DropZone[dragActive="true"] {
    background: #EAF2FF;
    border-color: #2563EB;
}
QLabel#DropIcon {
    background: #EAF2FF;
    color: #2563EB;
    border-radius: 11px;
    font-size: 12px;
    font-weight: 700;
}
QLabel#DropTitle {
    font-size: 14px;
    font-weight: 600;
    color: #16325C;
}
QLabel#DropHint {
    font-size: 11px;
    color: #64748B;
}
QLabel#DropAction {
    color: #2563EB;
    font-size: 11px;
    font-weight: 600;
}
QFrame#FileInfo {
    background: #F7FAFF;
    border: 1px solid #E1EAF8;
    border-radius: 11px;
}
QLabel#FileBadge {
    background: #EAF2FF;
    color: #1D4ED8;
    border-radius: 8px;
    font-size: 10px;
    font-weight: 700;
}
QLabel#FileName {
    font-size: 12px;
    font-weight: 600;
    color: #16325C;
}
QLabel#FileMeta {
    font-size: 10px;
    color: #64748B;
}
QLabel#InputError {
    color: #C2413A;
    font-size: 11px;
}
QLabel#InputWarning {
    color: #A4610A;
    font-size: 11px;
}
QLabel#LocalNote {
    color: #7C8DA6;
    font-size: 10px;
}
QLineEdit#OutputPath {
    background: #F8FAFF;
    border: 1px solid #D8E4F6;
    border-radius: 10px;
    padding: 8px 10px;
    color: #334155;
    font-size: 11px;
    selection-background-color: #DBEAFE;
}
QLineEdit#OutputPath:focus {
    background: #FFFFFF;
    border: 1px solid #7FB0F5;
}
QPushButton {
    font-family: "Microsoft YaHei UI", "Segoe UI", sans-serif;
}
QPushButton#Primary {
    background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
                                stop:0 #3B82F6, stop:1 #2563EB);
    color: #FFFFFF;
    border: 1px solid #1D4ED8;
    border-radius: 12px;
    padding: 13px 18px;
    font-size: 13px;
    font-weight: 700;
}
QPushButton#Primary:hover {
    background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
                                stop:0 #60A5FA, stop:1 #3B82F6);
    border-color: #2563EB;
}
QPushButton#Primary:pressed {
    background: #1E40AF;
    border-color: #1E3A8A;
}
QPushButton#Primary:focus {
    border: 2px solid #93C5FD;
}
QPushButton#Primary:disabled {
    background: #C9D9F2;
    border-color: #C9D9F2;
    color: #F8FAFF;
}
QPushButton#Ghost {
    background: #F5F8FF;
    color: #1E40AF;
    border: 1px solid #D8E5F8;
    border-radius: 9px;
    padding: 7px 12px;
    font-size: 11px;
}
QPushButton#Ghost:hover {
    background: #EAF2FF;
    border-color: #BFD6F7;
}
QPushButton#Ghost:pressed {
    background: #DCEBFF;
}
QPushButton#Ghost:disabled {
    color: #A8B8CF;
    background: #F7F9FD;
    border-color: #E5EDF8;
}
QPushButton#UpdateButton {
    background: #FFFFFF;
    color: #2563EB;
    border: 1px solid #A9C4EE;
    border-radius: 8px;
    padding: 5px 11px;
    font-size: 10px;
    font-weight: 600;
}
QPushButton#UpdateButton:hover {
    background: #EFF6FF;
    border-color: #7FA6E3;
}
QPushButton#UpdateButton:pressed {
    background: #DBEAFE;
}
QPushButton#UpdateButton:disabled {
    color: #A8B8CF;
    background: #F7F9FD;
    border-color: #DCE6F4;
}
QLabel#VersionLabel {
    color: #7C8DA6;
    font-size: 10px;
}
QPushButton#Quiet {
    background: transparent;
    color: #2563EB;
    border: none;
    padding: 5px 3px;
    font-size: 11px;
    font-weight: 600;
}
QPushButton#Quiet:hover {
    color: #1D4ED8;
}
QPushButton#Quiet:pressed {
    color: #1E40AF;
}
QPushButton#Danger {
    background: #FFF5F5;
    color: #C2413A;
    border: 1px solid #F4D4D1;
    border-radius: 9px;
    padding: 7px 12px;
    font-size: 11px;
    font-weight: 600;
}
QPushButton#Danger:hover {
    background: #FFEAEA;
    border-color: #EAB8B4;
}
QPushButton#Danger:pressed {
    background: #FBDADA;
}
QPushButton#Danger:disabled {
    background: #FAF6F5;
    color: #C6B4B1;
    border-color: #EEE4E2;
}
QLabel#SectionCaption {
    font-size: 10px;
    font-weight: 600;
    color: #4B6484;
}
QLabel#ButtonHint {
    color: #7C8DA6;
    font-size: 10px;
}
QLabel#ProgressPercent {
    color: #2563EB;
    font-size: 16px;
    font-weight: 700;
}
QLabel#ProgressTitle {
    font-size: 13px;
    font-weight: 600;
    color: #10213F;
}
QLabel#ProgressStatus {
    font-size: 11px;
    color: #64748B;
}
QProgressBar#CleanProgress {
    background: #E6EEFC;
    border: none;
    border-radius: 4px;
    min-height: 8px;
    max-height: 8px;
}
QProgressBar#CleanProgress::chunk {
    background: qlineargradient(x1:0, y1:0, x2:1, y2:0,
                                stop:0 #60A5FA, stop:1 #2563EB);
    border-radius: 4px;
}
QLabel#SuccessIcon {
    background: #E0F2FE;
    color: #0369A1;
    border-radius: 19px;
    font-size: 20px;
    font-weight: 700;
}
QLabel#SuccessTitle {
    font-size: 18px;
    font-weight: 700;
    color: #0B4A7A;
}
QLabel#SuccessSub {
    font-size: 11px;
    color: #64748B;
}
QFrame#StatBar {
    background: #F7FAFF;
    border: 1px solid #E2ECFB;
    border-radius: 11px;
}
QLabel#StatValue {
    font-size: 19px;
    font-weight: 700;
    color: #1D4ED8;
}
QLabel#StatLabel {
    font-size: 10px;
    color: #64748B;
}
QFrame#WarningBox {
    background: #FFFBEB;
    border: 1px solid #FDE68A;
    border-radius: 9px;
}
QLabel#WarningTitle {
    color: #92400E;
    font-size: 11px;
    font-weight: 600;
}
QLabel#WarningText {
    color: #854D0E;
    font-size: 10px;
}
QLabel#ErrorTitle {
    font-size: 15px;
    font-weight: 700;
    color: #B91C1C;
}
QLabel#ErrorMessage {
    font-size: 11px;
    color: #7F1D1D;
}
QLabel#Footer {
    color: #7C8DA6;
    font-size: 10px;
}
QFrame#SettingsPanel {
    background: #F7FAFF;
    border: 1px solid #E1EAF8;
    border-radius: 12px;
}
QLabel#SettingsTitle {
    font-size: 11px;
    font-weight: 700;
    color: #1E3A5F;
}
QLabel#FieldLabel {
    color: #64748B;
    font-size: 10px;
}
QLineEdit#ColumnEdit {
    background: #FFFFFF;
    border: 1px solid #D8E4F6;
    border-radius: 8px;
    padding: 5px 7px;
    font-size: 11px;
    font-weight: 600;
    color: #16325C;
}
QLineEdit#ColumnEdit:focus {
    border: 1px solid #7FB0F5;
}
QDoubleSpinBox#ParamSpin {
    background: #FFFFFF;
    border: 1px solid #D8E4F6;
    border-radius: 8px;
    padding: 4px 6px;
    font-size: 11px;
    color: #16325C;
}
QDoubleSpinBox#ParamSpin:focus {
    border: 1px solid #7FB0F5;
}
QPlainTextEdit#RunLog {
    background: #0B1220;
    color: #D6E4FF;
    border: 1px solid #16233A;
    border-radius: 11px;
    padding: 10px 12px;
    font-family: "Cascadia Mono", "Consolas", monospace;
    font-size: 11px;
    selection-background-color: #2563EB;
}
QLabel#LogHint {
    color: #7C8DA6;
    font-size: 10px;
}
QLabel#WarningTitle {
    color: #92400E;
    font-size: 11px;
    font-weight: 600;
}
QFrame#ModeBar {
    background: #FFFFFF;
    border: 1px solid #E1EAF8;
    border-radius: 12px;
}
QPushButton#Segment {
    background: transparent;
    color: #48627F;
    border: 1px solid transparent;
    border-radius: 8px;
    padding: 5px 18px;
    font-size: 12px;
    font-weight: 600;
}
QPushButton#Segment:hover {
    background: #EFF5FF;
    color: #1D4ED8;
}
QPushButton#Segment:checked {
    background: #2563EB;
    color: #FFFFFF;
    border-color: #1D4ED8;
}
QListWidget#BatchList, QListWidget#BatchResultList {
    background: #F8FAFF;
    border: 1px solid #E1EAF8;
    border-radius: 10px;
    padding: 4px 6px;
    color: #334155;
    font-size: 11px;
}
QListWidget#BatchList::item, QListWidget#BatchResultList::item {
    padding: 4px 6px;
    border-radius: 6px;
}
QListWidget#BatchList::item:selected, QListWidget#BatchResultList::item:selected {
    background: #DBEAFE;
    color: #1E3A8A;
}
QToolTip {
    background: #0F172A;
    color: #FFFFFF;
    border: none;
    padding: 5px 7px;
    font-size: 10px;
}
QScrollBar:vertical {
    background: transparent;
    width: 10px;
    margin: 4px 1px 4px 1px;
}
QScrollBar::handle:vertical {
    background: #C7D7EE;
    min-height: 32px;
    border-radius: 4px;
}
QScrollBar::handle:vertical:hover {
    background: #9CB9E8;
}
QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {
    height: 0;
}
QScrollBar::add-page:vertical, QScrollBar::sub-page:vertical {
    background: transparent;
}
QScrollBar:horizontal {
    background: transparent;
    height: 10px;
    margin: 1px 4px;
}
QScrollBar::handle:horizontal {
    background: #C7D7EE;
    min-width: 32px;
    border-radius: 4px;
}
QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal {
    width: 0;
}
"""


# ---------------------------------------------------------------------------
# 小工具
# ---------------------------------------------------------------------------
def _format_size(size: int) -> str:
    value = float(max(0, size))
    for unit in ("B", "KB", "MB", "GB"):
        if value < 1024 or unit == "GB":
            if unit == "B":
                return f"{int(value)} {unit}"
            return f"{value:.1f} {unit}"
        value /= 1024.0
    return f"{value:.1f} GB"


def _peek_sheet_names(path: Path) -> list[str]:
    """不加载单元格，快速读取工作簿里的工作表名称。"""
    ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    with zipfile.ZipFile(path) as archive:
        with archive.open("xl/workbook.xml") as stream:
            root = ElementTree.parse(stream).getroot()
    names = []
    for node in root.iter(f"{ns}sheet"):
        name = (node.get("name") or "").strip()
        if name:
            names.append(name)
    if not names:
        raise ValueError("工作簿中没有工作表")
    return names


def _inspect_nuclear_header(
    path: Path, sheet_index: int
) -> tuple[HeaderLayout | None, str]:
    """按表头文字检查核价模板；缺失或重复时返回可展示错误。"""
    try:
        from openpyxl import load_workbook

        workbook = load_workbook(path, read_only=True, data_only=True)
        try:
            sheet = workbook.worksheets[sheet_index - 1]
            return locate_header_layout(sheet), ""
        finally:
            workbook.close()
    except CleanerError as exc:
        return None, str(exc)
    except Exception as exc:  # 其他读取问题留给导出流程给出完整错误
        logger.debug("表头预检跳过：%s", exc)
        return None, ""


class _StableDoubleSpinBox(QDoubleSpinBox):
    """禁止鼠标滚轮误改清洗参数，只允许键盘输入或点击上下箭头。"""

    def wheelEvent(self, event) -> None:  # noqa: N802 - Qt 命名
        # 不调用父类，避免滚动主页面时把阈值“滚”掉。
        event.ignore()



def _build_app_icon() -> QIcon:
    """优先加载 assets/app.ico；资源缺失时退回运行时绘制的蓝白图标。"""
    icon_path = RESOURCE_DIR / "assets" / "app.ico"
    if icon_path.exists():
        icon = QIcon(str(icon_path))
        if not icon.isNull():
            return icon

    pixmap = QPixmap(64, 64)
    pixmap.fill(Qt.transparent)
    painter = QPainter(pixmap)
    try:
        painter.setRenderHint(QPainter.Antialiasing, True)
        painter.setPen(Qt.NoPen)
        painter.setBrush(QColor(ACCENT))
        painter.drawRoundedRect(3, 3, 58, 58, 14, 14)
        painter.setPen(QColor("#FFFFFF"))
        painter.setFont(QFont("Microsoft YaHei UI", 21, QFont.Bold))
        painter.drawText(pixmap.rect(), Qt.AlignCenter, "XL")
    finally:
        painter.end()
    return QIcon(pixmap)


def _refresh_style(widget: QWidget) -> None:
    style = widget.style()
    if style is not None:
        style.unpolish(widget)
        style.polish(widget)
    widget.update()


def _set_cursor(widget: QWidget) -> None:
    widget.setCursor(Qt.PointingHandCursor)


# ---------------------------------------------------------------------------
# 拖拽导入区域
# ---------------------------------------------------------------------------
class FileDropArea(QFrame):
    """紧凑的导入区域：支持点击选择和拖拽 .xlsx 文件。"""

    fileDropped = pyqtSignal(str)
    filesDropped = pyqtSignal(list)
    chooseRequested = pyqtSignal()

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setObjectName("DropZone")
        self.setAcceptDrops(True)
        self.setFixedHeight(92)
        self.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
        _set_cursor(self)

        layout = QHBoxLayout(self)
        layout.setContentsMargins(18, 12, 18, 12)
        layout.setSpacing(14)

        self.icon_label = QLabel("XLSX")
        self.icon_label.setObjectName("DropIcon")
        self.icon_label.setFixedSize(52, 36)
        self.icon_label.setAlignment(Qt.AlignCenter)
        layout.addWidget(self.icon_label, 0, Qt.AlignVCenter)

        text_box = QVBoxLayout()
        text_box.setSpacing(3)
        self.title_label = QLabel("点击选择，或拖拽 .xlsx 文件到这里")
        self.title_label.setObjectName("DropTitle")
        self.hint_label = QLabel("只处理第 3 个工作表（Template）· 数据从第 3 行开始")
        self.hint_label.setObjectName("DropHint")
        text_box.addWidget(self.title_label)
        text_box.addWidget(self.hint_label)
        layout.addLayout(text_box, 1)

        self.action_label = QLabel("选择文件  →")
        self.action_label.setObjectName("DropAction")
        layout.addWidget(self.action_label, 0, Qt.AlignVCenter)

        for label in (
            self.icon_label,
            self.title_label,
            self.hint_label,
            self.action_label,
        ):
            # 让点击事件落到整个拖拽区域，而不是子标签。
            label.setAttribute(Qt.WA_TransparentForMouseEvents, True)

    def _set_drag_active(self, active: bool) -> None:
        self.setProperty("dragActive", "true" if active else "false")
        _refresh_style(self)

    def set_file_loaded(self, file_name: str) -> None:
        self.title_label.setText("已导入：{}".format(file_name))
        self.hint_label.setText("点击此区域或拖入新文件即可更换")
        self.action_label.setText("重新选择  →")
        self.icon_label.setText("✓")

    def set_files_loaded(self, count: int) -> None:
        self.title_label.setText(f"已导入 {count} 个文件")
        self.hint_label.setText("点击此区域继续添加，或拖入新的 .xlsx 文件")
        self.action_label.setText("添加文件  →")
        self.icon_label.setText("✓")

    def reset_display(self) -> None:
        self.title_label.setText("点击选择，或拖拽 .xlsx 文件到这里")
        self.hint_label.setText("只处理第 3 个工作表（Template）· 数据从第 3 行开始")
        self.action_label.setText("选择文件  →")
        self.icon_label.setText("XLSX")

    def dragEnterEvent(self, event) -> None:  # noqa: N802
        urls = event.mimeData().urls() if event.mimeData().hasUrls() else []
        if any(url.isLocalFile() for url in urls):
            event.acceptProposedAction()
            self._set_drag_active(True)
        else:
            event.ignore()

    def dragLeaveEvent(self, event) -> None:  # noqa: N802
        self._set_drag_active(False)
        super().dragLeaveEvent(event)

    def dropEvent(self, event) -> None:  # noqa: N802
        self._set_drag_active(False)
        urls = event.mimeData().urls() if event.mimeData().hasUrls() else []
        paths = [url.toLocalFile() for url in urls if url.isLocalFile()]
        if paths:
            self.filesDropped.emit(paths)
            self.fileDropped.emit(paths[0])
            event.acceptProposedAction()
            return
        event.ignore()

    def mouseReleaseEvent(self, event) -> None:  # noqa: N802
        if event.button() == Qt.LeftButton and self.rect().contains(event.pos()):
            self.chooseRequested.emit()
            event.accept()
            return
        super().mouseReleaseEvent(event)


# ---------------------------------------------------------------------------
# 后台工作线程
# ---------------------------------------------------------------------------
class ExportWorker(QObject):
    progressChanged = pyqtSignal(int, str)
    succeeded = pyqtSignal(object)
    failed = pyqtSignal(str, str)
    interrupted = pyqtSignal()
    finished = pyqtSignal()

    def __init__(
        self,
        input_path: Path,
        output_path: Path,
        config: CleanerConfig,
        stop_event: threading.Event,
    ) -> None:
        super().__init__()
        self.input_path = input_path
        self.output_path = output_path
        self.config = config
        self.stop_event = stop_event

    @pyqtSlot()
    def run(self) -> None:
        logger.info("后台清洗线程启动")
        try:
            result = process_workbook(
                self.input_path,
                self.output_path,
                progress=lambda pct, message: self.progressChanged.emit(pct, message),
                config=self.config,
                stop_event=self.stop_event,
            )
        except ProcessInterruptedError:
            # 用户主动中止：不进入 failed，避免弹出“处理失败”的错误卡片。
            logger.warning("后台清洗线程收到中止信号，未保存文件")
            self.interrupted.emit()
        except CleanerError as exc:
            logger.error("后台清洗业务错误：%s", exc, exc_info=True)
            self.failed.emit(str(exc), traceback.format_exc())
        except Exception as exc:  # pragma: no cover - 兜底
            logger.exception("后台清洗未预期错误")
            self.failed.emit(f"发生未预期的错误：{exc}", traceback.format_exc())
        else:
            logger.info("后台清洗线程成功完成")
            self.succeeded.emit(result)
        finally:
            self.finished.emit()


@dataclass
class BatchFileResult:
    """批量任务中单个文件的处理结果。"""

    input_path: Path
    output_path: Path | None
    ok: bool
    message: str = ""
    result: object | None = None
    output_paths: list[Path] = field(default_factory=list)


@dataclass
class BatchSummary:
    """一次批量任务的整体结果。"""

    results: list[BatchFileResult]
    interrupted: bool
    elapsed_seconds: float


class BatchWorker(QObject):
    """顺序处理多个文件；单个文件失败不会中断其余文件。"""

    progressChanged = pyqtSignal(int, str)
    fileFinished = pyqtSignal(str, bool, str)
    completed = pyqtSignal(object)
    finished = pyqtSignal()

    def __init__(
        self,
        input_paths: list[Path],
        mode: str,
        nuclear_config: CleanerConfig | None,
        activity_config: ActivityConfig | None,
        stop_event: threading.Event,
        output_dir: Path | None = None,
    ) -> None:
        super().__init__()
        self.input_paths = input_paths
        self.mode = mode
        self.nuclear_config = nuclear_config
        self.activity_config = activity_config
        self.stop_event = stop_event
        self.output_dir = Path(output_dir) if output_dir is not None else None

    def _target_dir(self, input_path: Path) -> Path:
        """统一输出目录为空时，沿用原来的“输出到各源文件同目录”行为。"""
        return self.output_dir if self.output_dir is not None else input_path.parent

    def _output_path(self, input_path: Path) -> Path:
        # 批量导出默认放在每个源文件的同级目录，只追加 ASCII 后缀 cleaned；
        # 用户统一指定导出目录后，所有文件都写入该目录。
        return self._target_dir(input_path) / f"{input_path.stem}_cleaned.xlsx"

    def _run_activity(
        self, input_path: Path, index: int, total: int
    ) -> tuple[ActivityResult, list[Path]]:
        """活动文件先输出到临时文件，确认行数后再改名或拆分。"""
        base_stem = activity_output_stem(input_path)
        target_dir = self._target_dir(input_path)
        staging = target_dir / f".{base_stem}_cleaning.tmp.xlsx"
        try:
            staging.unlink(missing_ok=True)
        except OSError:
            pass

        created: list[Path] = []
        try:
            result = process_activity_workbook(
                input_path,
                staging,
                progress=lambda pct, msg: self._file_progress(
                    index,
                    total,
                    input_path.name,
                    int(pct * 0.72),
                    msg,
                ),
                config=self.activity_config,
                stop_event=self.stop_event,
            )
            if result.data_rows_after <= ACTIVITY_MAX_ROWS:
                target = target_dir / f"{base_stem}_cleaned.xlsx"
                try:
                    os.replace(staging, target)
                except OSError as exc:
                    raise ActivityError(f"无法写入导出文件：{target}（{exc}）") from exc
                result.output_path = target
                created.append(target)
                self._file_progress(
                    index,
                    total,
                    input_path.name,
                    100,
                    f"活动清洗完成：{target.name}",
                )
            else:
                split_paths = split_activity_workbook(
                    staging,
                    target_dir,
                    base_stem,
                    max_rows=ACTIVITY_MAX_ROWS,
                    progress=lambda pct, msg: self._file_progress(
                        index,
                        total,
                        input_path.name,
                        int(72 + pct * 0.28),
                        msg,
                    ),
                    stop_event=self.stop_event,
                )
                created.extend(split_paths)
                result.output_path = split_paths[0]
                self._file_progress(
                    index,
                    total,
                    input_path.name,
                    100,
                    f"已拆分为 {len(split_paths)} 个文件，首个：{split_paths[0].name}",
                )
            return result, created
        except Exception:
            for path in created:
                try:
                    path.unlink(missing_ok=True)
                except OSError:
                    pass
            raise
        finally:
            try:
                staging.unlink(missing_ok=True)
            except OSError:
                pass

    def run(self) -> None:
        total = max(1, len(self.input_paths))
        results: list[BatchFileResult] = []
        interrupted = False
        started = time.perf_counter()
        logger.info("批量任务开始 | mode=%s | files=%d", self.mode, len(self.input_paths))

        for index, input_path in enumerate(self.input_paths):
            if self.stop_event.is_set():
                interrupted = True
                break
            output_path = self._output_path(input_path)
            self.progressChanged.emit(
                int(index / total * 100),
                f"[{index + 1}/{total}] 正在处理 {input_path.name}",
            )
            try:
                if self.mode == "activity":
                    result, output_paths = self._run_activity(input_path, index, total)
                else:
                    result = process_workbook(
                        input_path,
                        output_path,
                        progress=lambda pct, msg, idx=index: self._file_progress(
                            idx, total, input_path.name, pct, msg
                        ),
                        config=self.nuclear_config,
                        stop_event=self.stop_event,
                    )
                    output_paths = [output_path]
            except ProcessInterruptedError:
                interrupted = True
                logger.warning("批量任务在 %s 处被用户中止", input_path.name)
                break
            except (CleanerError, ActivityError) as exc:
                message = str(exc)
                logger.error("批量文件处理失败：%s | %s", input_path, message, exc_info=True)
                results.append(
                    BatchFileResult(input_path, None, False, message)
                )
                self.fileFinished.emit(str(input_path), False, message)
                continue
            except Exception as exc:  # pragma: no cover - 兜底
                message = f"发生未预期的错误：{exc}"
                logger.exception("批量文件处理出现未预期错误：%s", input_path)
                results.append(
                    BatchFileResult(input_path, None, False, message)
                )
                self.fileFinished.emit(str(input_path), False, message)
                continue

            primary_output = output_paths[0]
            success_message = (
                ", ".join(path.name for path in output_paths)
                if len(output_paths) > 1
                else str(primary_output)
            )
            results.append(
                BatchFileResult(
                    input_path,
                    primary_output,
                    True,
                    success_message,
                    result,
                    output_paths=output_paths,
                )
            )
            logger.info(
                "批量文件完成：%s -> %s（%d 个输出）",
                input_path,
                primary_output,
                len(output_paths),
            )
            self.fileFinished.emit(str(input_path), True, success_message)
            self.progressChanged.emit(
                int((index + 1) / total * 100),
                f"[{index + 1}/{total}] 已完成 {input_path.name}",
            )

        elapsed = time.perf_counter() - started
        logger.info(
            "批量任务结束 | mode=%s | 成功=%d | 失败=%d | interrupted=%s | %.2fs",
            self.mode,
            sum(1 for item in results if item.ok),
            sum(1 for item in results if not item.ok),
            interrupted,
            elapsed,
        )
        self.completed.emit(BatchSummary(results, interrupted, elapsed))
        self.finished.emit()

    def _file_progress(
        self,
        index: int,
        total: int,
        file_name: str,
        percent: int,
        message: str,
    ) -> None:
        percent = max(0, min(100, int(percent)))
        overall = int((index + percent / 100.0) / total * 100)
        self.progressChanged.emit(overall, f"[{index + 1}/{total}] {file_name} · {message}")


# ---------------------------------------------------------------------------
# 主窗口
# ---------------------------------------------------------------------------
class UpdateSignals(QObject):
    """后台线程通过它把更新相关结果安全地送回主线程。"""

    checkSucceeded = pyqtSignal(object)
    checkFailed = pyqtSignal(str)
    downloadProgress = pyqtSignal(int)
    downloadSucceeded = pyqtSignal(str)
    downloadFailed = pyqtSignal(str)
    downloadCancelled = pyqtSignal()


class MainWindow(QMainWindow):
    exportFinished = pyqtSignal(bool)

    def __init__(self, settings_path: Path | None = None) -> None:
        super().__init__()
        setup_logging()
        install_exception_hooks()
        self.settings_path = Path(settings_path) if settings_path else APP_SETTINGS_PATH
        self._settings_save_error_shown = False
        self.selected_file: Path | None = None
        self._batch_files: list[Path] = []
        self._mode = "nuclear"
        self._batch_results: list[BatchFileResult] = []
        self.last_output: Path | None = None
        self._target_ok = False
        self._processing = False
        self._stop_requested = False
        self._stop_event = threading.Event()
        self._thread: QThread | None = None
        self._worker: ExportWorker | BatchWorker | None = None
        self._last_error_detail = ""
        self._last_logged_message = ""
        self._update_checking = False
        self._update_info: UpdateInfo | None = None
        self._update_downloading = False
        self._update_cancel: threading.Event | None = None
        self._update_helper_process = None
        self._closing_for_update = False
        self._update_thread: threading.Thread | None = None
        self._update_download_thread: threading.Thread | None = None

        self.setWindowTitle(APP_NAME)
        self.setMinimumSize(780, 620)
        self.setWindowIcon(_build_app_icon())
        self._build_ui()
        self.setStyleSheet(STYLE_SHEET)
        self._update_signals = UpdateSignals()
        self._update_signals.checkSucceeded.connect(
            self._on_update_checked, Qt.QueuedConnection
        )
        self._update_signals.checkFailed.connect(
            self._on_update_check_failed, Qt.QueuedConnection
        )
        self._update_signals.downloadProgress.connect(
            self._on_update_progress, Qt.QueuedConnection
        )
        self._update_signals.downloadSucceeded.connect(
            self._on_update_download_succeeded, Qt.QueuedConnection
        )
        self._update_signals.downloadFailed.connect(
            self._on_update_download_failed, Qt.QueuedConnection
        )
        self._update_signals.downloadCancelled.connect(
            self._on_update_download_cancelled, Qt.QueuedConnection
        )
        self._center_on_screen()
        self._reset_state(clear_file=True)
        self._load_saved_settings()

    # ------------------------------------------------------------------
    # 构建界面
    # ------------------------------------------------------------------
    def _build_ui(self) -> None:
        shell = QWidget()
        shell.setObjectName("Page")
        shell_layout = QVBoxLayout(shell)
        shell_layout.setContentsMargins(24, 18, 24, 14)
        shell_layout.setSpacing(10)

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.NoFrame)
        scroll.setStyleSheet("QScrollArea { background: transparent; }")
        self._scroll = scroll
        shell_layout.addWidget(scroll, 1)

        page = QWidget()
        page.setObjectName("Page")
        scroll.setWidget(page)

        outer = QVBoxLayout(page)
        outer.setContentsMargins(0, 0, 0, 4)
        outer.setSpacing(0)

        content = QWidget()
        content.setMaximumWidth(980)
        content.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Preferred)
        outer.addWidget(content)

        root = QVBoxLayout(content)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(12)

        root.addWidget(self._build_header())
        root.addWidget(self._build_mode_bar())
        root.addWidget(self._build_import_card())
        root.addWidget(self._build_log_card(), 1)

        self.result_card = self._build_result_card()
        self.result_card.setVisible(False)
        root.addWidget(self.result_card)

        self.batch_result_card = self._build_batch_result_card()
        self.batch_result_card.setVisible(False)
        root.addWidget(self.batch_result_card)

        self.error_card = self._build_error_card()
        self.error_card.setVisible(False)
        root.addWidget(self.error_card)

        footer = QLabel(
            "处理目标：第 3 个工作表（或 Template）· 自动识别表头与列 · 导出保留原表格式"
        )
        footer.setObjectName("Footer")
        footer.setWordWrap(True)
        footer.setAlignment(Qt.AlignCenter)
        root.addWidget(footer)

        # 进度条常驻窗口底部，滚动日志时依然能看到进度和“停止处理”按钮。
        self.progress_card = self._build_progress_card()
        shell_layout.addWidget(self.progress_card, 0)

        self.setCentralWidget(shell)

    def _build_mode_bar(self) -> QWidget:
        bar = QFrame()
        bar.setObjectName("ModeBar")
        layout = QHBoxLayout(bar)
        layout.setContentsMargins(14, 8, 14, 8)
        layout.setSpacing(8)
        label = QLabel("处理模式")
        label.setObjectName("SectionCaption")
        layout.addWidget(label)

        self.mode_buttons: dict[str, QPushButton] = {}
        for key, text in (("nuclear", "核价助手"), ("activity", "活动助手")):
            button = QPushButton(text)
            button.setObjectName("Segment")
            button.setCheckable(True)
            button.setMinimumHeight(30)
            button.clicked.connect(lambda _checked=False, value=key: self._set_mode(value))
            _set_cursor(button)
            layout.addWidget(button)
            self.mode_buttons[key] = button
        self.mode_buttons["nuclear"].setChecked(True)

        hint = QLabel("核价：按表头定位 + 两步删除 + Accept · 活动：价格封顶 + 数量补齐")
        hint.setObjectName("LogHint")
        layout.addWidget(hint, 1)

        self.save_settings_button = QPushButton("保存参数")
        self.save_settings_button.setObjectName("Ghost")
        self.save_settings_button.setToolTip("将当前模式与全部清洗参数保存到本机，下次启动自动恢复")
        self.save_settings_button.clicked.connect(self.save_settings)
        _set_cursor(self.save_settings_button)
        layout.addWidget(self.save_settings_button)
        return bar

    def _set_mode(self, mode: str, *, log: bool = True) -> None:
        if self._processing or mode not in ("nuclear", "activity"):
            return
        self._mode = mode
        for key, button in self.mode_buttons.items():
            button.setChecked(key == mode)
        is_activity = mode == "activity"
        is_batch = bool(self._batch_files)
        self.nuclear_settings_panel.setVisible(not is_activity)
        self.activity_settings_panel.setVisible(is_activity)
        if not is_batch and self.selected_file is None:
            self.drop_area.reset_display()
        self.file_list.setVisible(is_batch)
        self.batch_actions.setVisible(is_batch)
        self.file_info.setVisible(
            self.selected_file is not None and not is_batch and not is_activity
        )
        self._sync_output_ui()
        self.batch_output_hint.setVisible(is_batch or is_activity)
        if is_batch:
            self.export_button.setText(
                f"批量导出（{len(self._batch_files)} 个文件）"
            )
        else:
            self.export_button.setText("导出表格")
        self.export_button.setEnabled(
            bool(self._batch_files) if (is_activity or is_batch) else (
                self.selected_file is not None and self._target_ok
            )
        )
        if hasattr(self, "export_hint"):
            self.export_hint.setText(
                "●  活动清洗全自动执行 · 超 3000 行自动拆分 · 可随时停止"
                if is_activity
                else "●  按表头自动定位列 · 清洗流程全自动执行 · 处理中界面保持响应 · 可随时停止"
            )
        if log:
            if is_activity:
                self._append_log("已切换到活动助手模式。")
            else:
                self._append_log("已切换到核价助手模式。")

    def _build_header(self) -> QWidget:
        header = QWidget()
        layout = QHBoxLayout(header)
        layout.setContentsMargins(2, 0, 2, 2)
        layout.setSpacing(13)

        icon = QLabel()
        icon.setFixedSize(48, 48)
        icon.setPixmap(_build_app_icon().pixmap(48, 48))
        icon.setScaledContents(True)
        layout.addWidget(icon)

        titles = QVBoxLayout()
        titles.setSpacing(2)
        title = QLabel(APP_NAME)
        title.setObjectName("AppTitle")
        subtitle = QLabel("核价清洗 · 活动批处理 · 处理过程实时记录")
        subtitle.setObjectName("AppSubtitle")
        titles.addWidget(title)
        titles.addWidget(subtitle)
        layout.addLayout(titles, 1)

        badge = QLabel("●  仅本机处理，数据不上传")
        badge.setObjectName("PrivacyBadge")
        badge.setAlignment(Qt.AlignCenter)
        layout.addWidget(badge, 0, Qt.AlignVCenter)
        return header

    def _build_import_card(self) -> QWidget:
        card = QFrame()
        card.setObjectName("Card")
        layout = QVBoxLayout(card)
        layout.setContentsMargins(22, 18, 22, 18)
        layout.setSpacing(10)

        title = QLabel("导入与导出")
        title.setObjectName("CardTitle")
        layout.addWidget(title)

        subtitle = QLabel("选择一个或多个 .xlsx 文件，确认参数后导出；原始文件不会被修改。")
        subtitle.setObjectName("CardSubtitle")
        subtitle.setWordWrap(True)
        layout.addWidget(subtitle)

        self.drop_area = FileDropArea()
        self.drop_area.chooseRequested.connect(self.choose_file)
        self.drop_area.filesDropped.connect(self._on_dropped_paths)
        layout.addWidget(self.drop_area)

        batch_entry = QHBoxLayout()
        batch_entry.setContentsMargins(0, 0, 0, 0)
        self.batch_import_button = QPushButton("批量导入多个文件")
        self.batch_import_button.setObjectName("Ghost")
        self.batch_import_button.clicked.connect(self.choose_batch_files)
        _set_cursor(self.batch_import_button)
        batch_entry.addWidget(self.batch_import_button)
        batch_hint = QLabel("也可以一次拖入多个 .xlsx；活动助手按第三个工作表批量处理")
        batch_hint.setObjectName("LogHint")
        batch_entry.addWidget(batch_hint, 1)
        layout.addLayout(batch_entry)

        self.file_list = QListWidget()
        self.file_list.setObjectName("BatchList")
        self.file_list.setMaximumHeight(108)
        self.file_list.setVisible(False)
        layout.addWidget(self.file_list)

        self.batch_actions = QWidget()
        batch_actions_layout = QHBoxLayout(self.batch_actions)
        batch_actions_layout.setContentsMargins(0, 0, 0, 0)
        batch_actions_layout.setSpacing(8)
        self.batch_count_label = QLabel("尚未选择文件")
        self.batch_count_label.setObjectName("LogHint")
        batch_actions_layout.addWidget(self.batch_count_label, 1)
        self.remove_file_button = QPushButton("移除选中")
        self.remove_file_button.setObjectName("Quiet")
        self.remove_file_button.clicked.connect(self._remove_selected_files)
        _set_cursor(self.remove_file_button)
        batch_actions_layout.addWidget(self.remove_file_button)
        self.clear_files_button = QPushButton("清空列表")
        self.clear_files_button.setObjectName("Quiet")
        self.clear_files_button.clicked.connect(self.clear_batch_files)
        _set_cursor(self.clear_files_button)
        batch_actions_layout.addWidget(self.clear_files_button)
        self.batch_actions.setVisible(False)
        layout.addWidget(self.batch_actions)

        self.file_info = QFrame()
        self.file_info.setObjectName("FileInfo")
        file_layout = QHBoxLayout(self.file_info)
        file_layout.setContentsMargins(10, 7, 10, 7)
        file_layout.setSpacing(9)

        badge = QLabel("XLSX")
        badge.setObjectName("FileBadge")
        badge.setFixedSize(42, 26)
        badge.setAlignment(Qt.AlignCenter)
        file_layout.addWidget(badge)

        file_text = QVBoxLayout()
        file_text.setSpacing(1)
        self.file_name_label = QLabel("—")
        self.file_name_label.setObjectName("FileName")
        self.file_meta_label = QLabel("")
        self.file_meta_label.setObjectName("FileMeta")
        self.file_meta_label.setWordWrap(True)
        file_text.addWidget(self.file_name_label)
        file_text.addWidget(self.file_meta_label)
        file_layout.addLayout(file_text, 1)

        self.change_button = QPushButton("更换文件")
        self.change_button.setObjectName("Ghost")
        self.change_button.clicked.connect(self.choose_file)
        _set_cursor(self.change_button)
        file_layout.addWidget(self.change_button)
        self.file_info.setVisible(False)
        layout.addWidget(self.file_info)

        self.file_error = QLabel("")
        self.file_error.setObjectName("InputError")
        self.file_error.setWordWrap(True)
        self.file_error.setVisible(False)
        layout.addWidget(self.file_error)

        self.file_warning = QLabel("")
        self.file_warning.setObjectName("InputWarning")
        self.file_warning.setWordWrap(True)
        self.file_warning.setVisible(False)
        layout.addWidget(self.file_warning)

        self.nuclear_settings_panel = self._build_settings_panel()
        layout.addWidget(self.nuclear_settings_panel)
        self.activity_settings_panel = self._build_activity_settings_panel()
        self.activity_settings_panel.setVisible(False)
        layout.addWidget(self.activity_settings_panel)

        self.output_label = QLabel("导出位置（单文件）")
        self.output_label.setObjectName("SectionCaption")
        self.output_label.setToolTip("单文件核价模式可自定义导出路径")
        layout.addWidget(self.output_label)

        output_row = QHBoxLayout()
        output_row.setSpacing(8)
        self.output_edit = QLineEdit()
        self.output_edit.setObjectName("OutputPath")
        self.output_edit.setPlaceholderText("导入文件后自动生成，或点击“更改导出路径”指定目录")
        self.output_edit.setClearButtonEnabled(True)
        self.output_edit.setMinimumHeight(34)
        output_row.addWidget(self.output_edit, 1)

        self.browse_output_button = QPushButton("更改导出路径")
        self.browse_output_button.setObjectName("Ghost")
        self.browse_output_button.setMinimumHeight(34)
        self.browse_output_button.clicked.connect(self.choose_output_path)
        _set_cursor(self.browse_output_button)
        output_row.addWidget(self.browse_output_button)
        layout.addLayout(output_row)

        self.batch_output_hint = QLabel(
            "批量输出：默认保存到各源文件所在目录；可点击上方“选择导出目录”统一指定；"
            "活动表自动去除 Template_数字 前缀，超过 3000 行自动拆分并编号"
        )
        self.batch_output_hint.setObjectName("LogHint")
        self.batch_output_hint.setWordWrap(True)
        self.batch_output_hint.setVisible(False)
        layout.addWidget(self.batch_output_hint)

        self.export_button = QPushButton("导出表格")
        self.export_button.setObjectName("Primary")
        self.export_button.setMinimumHeight(42)
        self.export_button.clicked.connect(self._on_export_clicked)
        _set_cursor(self.export_button)
        layout.addWidget(self.export_button)

        self.export_hint = QLabel("●  按表头自动定位列 · 清洗流程全自动执行 · 处理中界面保持响应 · 可随时停止")
        self.export_hint.setObjectName("ButtonHint")
        self.export_hint.setAlignment(Qt.AlignCenter)
        layout.addWidget(self.export_hint)
        return card

    def _build_settings_panel(self) -> QWidget:
        panel = QFrame()
        panel.setObjectName("SettingsPanel")
        layout = QVBoxLayout(panel)
        layout.setContentsMargins(12, 9, 12, 10)
        layout.setSpacing(6)

        head = QHBoxLayout()
        head.setSpacing(8)
        title = QLabel("清洗参数（高级设置）")
        title.setObjectName("SettingsTitle")
        head.addWidget(title)
        head.addStretch(1)
        self.reset_settings_button = QPushButton("恢复默认")
        self.reset_settings_button.setObjectName("Quiet")
        self.reset_settings_button.clicked.connect(self.reset_config)
        _set_cursor(self.reset_settings_button)
        head.addWidget(self.reset_settings_button)
        layout.addLayout(head)

        grid = QGridLayout()
        grid.setHorizontalSpacing(12)
        grid.setVerticalSpacing(4)

        parameter_labels = (
            "供货价\n（当前基础价格 =）",
            "活动价\n（推荐基础价格 <）",
            "低价\n（推荐基础价格 ≤）",
        )
        for column, text in enumerate(parameter_labels):
            label = QLabel(text)
            label.setObjectName("FieldLabel")
            grid.addWidget(label, 0, column)

        self.supply_spin = self._make_param_spin(11.0)
        self.activity_spin = self._make_param_spin(3.2)
        self.low_spin = self._make_param_spin(3.0)
        for spin in (self.supply_spin, self.activity_spin, self.low_spin):
            spin.setRange(0, 1_000_000_000)
        self.supply_spin.setToolTip("当前基础价格列等于该值的行，参与活动价规则判断")
        self.activity_spin.setToolTip("推荐基础价格列严格小于该值的行会被删除（需同时满足供货价条件）")
        self.low_spin.setToolTip("推荐基础价格列小于等于该值的行整行删除")
        grid.addWidget(self.supply_spin, 1, 0)
        grid.addWidget(self.activity_spin, 1, 1)
        grid.addWidget(self.low_spin, 1, 2)
        for column in range(3):
            grid.setColumnStretch(column, 1)
        layout.addLayout(grid)

        # 参数变更审计：只记录，不自动修改。导入文件时另行打印一次快照，
        # 若有人误触键盘/滚轮，可在日志里看到变化发生在哪一步之后。
        for spin in (self.supply_spin, self.activity_spin, self.low_spin):
            spin.editingFinished.connect(self._log_settings_snapshot)
        return panel

    def _build_activity_settings_panel(self) -> QWidget:
        panel = QFrame()
        panel.setObjectName("SettingsPanel")
        layout = QVBoxLayout(panel)
        layout.setContentsMargins(12, 9, 12, 10)
        layout.setSpacing(6)

        head = QHBoxLayout()
        head.setSpacing(8)
        title = QLabel("活动参数（高级设置）")
        title.setObjectName("SettingsTitle")
        head.addWidget(title)
        head.addStretch(1)
        self.reset_activity_button = QPushButton("恢复默认")
        self.reset_activity_button.setObjectName("Quiet")
        self.reset_activity_button.clicked.connect(self.reset_activity_config)
        _set_cursor(self.reset_activity_button)
        head.addWidget(self.reset_activity_button)
        layout.addLayout(head)

        grid = QGridLayout()
        grid.setHorizontalSpacing(12)
        grid.setVerticalSpacing(4)
        labels = (
            "C 列字母",
            "C 列阈值\n（C ＜ 此值删除）",
            "C 列替换值\n（C ≥ 3.2 改为此值）",
            "D 列字母",
            "D 列数值",
        )
        for column, text in enumerate(labels):
            label = QLabel(text)
            label.setObjectName("FieldLabel")
            grid.addWidget(label, 0, column)

        self.act_col_c_edit = self._make_column_edit("C")
        self.act_col_d_edit = self._make_column_edit("D")
        self.act_c_threshold_spin = self._make_param_spin(3.2)
        self.act_c_replacement_spin = self._make_param_spin(3.2)
        self.act_d_value_spin = self._make_param_spin(3000.0)
        self.act_c_threshold_spin.setDecimals(2)
        self.act_c_replacement_spin.setDecimals(2)
        self.act_d_value_spin.setDecimals(0)
        self.act_d_value_spin.setSingleStep(100.0)
        self.act_col_c_edit.setToolTip("Activity base price-USD 所在列")
        self.act_col_d_edit.setToolTip("Activity quantity 所在列")
        self.act_c_threshold_spin.setToolTip("C 列大于等于该值的行保留")
        self.act_c_replacement_spin.setToolTip("C 列大于等于阈值的行改为该值")
        self.act_d_value_spin.setToolTip("D 列所有数值统一改为该值")
        grid.addWidget(self.act_col_c_edit, 1, 0)
        grid.addWidget(self.act_c_threshold_spin, 1, 1)
        grid.addWidget(self.act_c_replacement_spin, 1, 2)
        grid.addWidget(self.act_col_d_edit, 1, 3)
        grid.addWidget(self.act_d_value_spin, 1, 4)
        for column in range(5):
            grid.setColumnStretch(column, 1)
        layout.addLayout(grid)

        for edit in (self.act_col_c_edit, self.act_col_d_edit):
            edit.editingFinished.connect(self._log_settings_snapshot)
        for spin in (
            self.act_c_threshold_spin,
            self.act_c_replacement_spin,
            self.act_d_value_spin,
        ):
            spin.editingFinished.connect(self._log_settings_snapshot)
        return panel

    @staticmethod
    def _make_column_edit(value: str) -> QLineEdit:
        edit = QLineEdit(value)
        edit.setObjectName("ColumnEdit")
        edit.setMaxLength(3)
        edit.setFixedWidth(54)
        edit.setAlignment(Qt.AlignCenter)
        edit.setValidator(
            QRegularExpressionValidator(QRegularExpression("[A-Za-z]{1,3}"))
        )
        return edit

    @staticmethod
    def _make_param_spin(value: float) -> QDoubleSpinBox:
        spin = _StableDoubleSpinBox()
        spin.setObjectName("ParamSpin")
        spin.setDecimals(4)
        spin.setRange(-1_000_000_000, 1_000_000_000)
        spin.setSingleStep(0.1)
        spin.setValue(value)
        spin.setMinimumHeight(28)
        spin.setMaximumWidth(130)
        spin.setFocusPolicy(Qt.StrongFocus)
        return spin

    def _build_log_card(self) -> QWidget:
        card = QFrame()
        card.setObjectName("Card")
        layout = QVBoxLayout(card)
        layout.setContentsMargins(22, 15, 22, 15)
        layout.setSpacing(8)

        head = QHBoxLayout()
        head.setSpacing(8)
        title = QLabel("运行日志")
        title.setObjectName("CardTitle")
        head.addWidget(title)
        hint = QLabel("每一步处理都会实时显示在这里")
        hint.setObjectName("LogHint")
        head.addWidget(hint)
        head.addStretch(1)
        self.export_diag_button = QPushButton("导出诊断包")
        self.export_diag_button.setObjectName("Quiet")
        self.export_diag_button.setToolTip(
            "将最新运行日志、当前配置和系统环境信息打包为 zip，便于排查卡死问题"
        )
        self.export_diag_button.clicked.connect(self.export_diagnostic_bundle)
        _set_cursor(self.export_diag_button)
        head.addWidget(self.export_diag_button)

        clear_button = QPushButton("清空")
        clear_button.setObjectName("Quiet")
        clear_button.clicked.connect(self.clear_log)
        _set_cursor(clear_button)
        head.addWidget(clear_button)
        layout.addLayout(head)

        self.log_view = QPlainTextEdit()
        self.log_view.setObjectName("RunLog")
        self.log_view.setReadOnly(True)
        self.log_view.setMaximumBlockCount(2000)
        self.log_view.setMinimumHeight(150)
        self.log_view.setPlaceholderText(
            "导入文件并点击导出后，这里会实时显示每个文件的处理进度。"
        )
        layout.addWidget(self.log_view, 1)
        return card

    def _build_progress_card(self) -> QWidget:
        card = QFrame()
        card.setObjectName("Card")
        layout = QVBoxLayout(card)
        layout.setContentsMargins(18, 8, 18, 8)
        layout.setSpacing(5)

        top = QHBoxLayout()
        top.setSpacing(10)
        title = QLabel("处理进度")
        title.setObjectName("ProgressTitle")
        top.addWidget(title)

        self.progress_status = QLabel("等待开始…")
        self.progress_status.setObjectName("ProgressStatus")
        self.progress_status.setWordWrap(False)
        top.addWidget(self.progress_status, 1)

        self.progress_percent = QLabel("0%")
        self.progress_percent.setObjectName("ProgressPercent")
        top.addWidget(self.progress_percent)
        layout.addLayout(top)

        bottom = QHBoxLayout()
        bottom.setSpacing(12)
        self.progress_bar = QProgressBar()
        self.progress_bar.setObjectName("CleanProgress")
        self.progress_bar.setRange(0, 100)
        self.progress_bar.setValue(0)
        self.progress_bar.setTextVisible(False)
        bottom.addWidget(self.progress_bar, 1)

        self.stop_button = QPushButton("停止处理")
        self.stop_button.setObjectName("Danger")
        self.stop_button.setMinimumHeight(28)
        self.stop_button.setEnabled(False)
        self.stop_button.clicked.connect(self._on_stop_clicked)
        _set_cursor(self.stop_button)
        bottom.addWidget(self.stop_button)
        layout.addLayout(bottom)

        version_row = QHBoxLayout()
        version_row.setSpacing(10)
        version_row.addStretch(1)
        self.update_button = QPushButton("下载新版本")
        self.update_button.setObjectName("UpdateButton")
        self.update_button.setMinimumHeight(28)
        self.update_button.setVisible(False)
        self.update_button.clicked.connect(self._on_update_clicked)
        _set_cursor(self.update_button)
        version_row.addWidget(self.update_button)
        self.version_label = QLabel(f"当前版本 v{APP_VERSION}")
        self.version_label.setObjectName("VersionLabel")
        version_row.addWidget(self.version_label)
        layout.addLayout(version_row)
        return card

    def _build_result_card(self) -> QWidget:
        card = QFrame()
        card.setObjectName("Card")
        layout = QVBoxLayout(card)
        layout.setContentsMargins(22, 17, 22, 17)
        layout.setSpacing(10)

        head = QHBoxLayout()
        head.setSpacing(11)
        icon = QLabel("✓")
        icon.setObjectName("SuccessIcon")
        icon.setFixedSize(38, 38)
        icon.setAlignment(Qt.AlignCenter)
        head.addWidget(icon)

        titles = QVBoxLayout()
        titles.setSpacing(1)
        title = QLabel("清洗完成，文件已导出")
        title.setObjectName("SuccessTitle")
        self.result_sub = QLabel("")
        self.result_sub.setObjectName("SuccessSub")
        self.result_sub.setWordWrap(True)
        titles.addWidget(title)
        titles.addWidget(self.result_sub)
        head.addLayout(titles, 1)

        self.open_file_button = QPushButton("打开导出文件")
        self.open_file_button.setObjectName("Primary")
        self.open_file_button.setMinimumHeight(36)
        self.open_file_button.clicked.connect(self.open_output_file)
        _set_cursor(self.open_file_button)
        head.addWidget(self.open_file_button)

        self.open_folder_button = QPushButton("打开所在文件夹")
        self.open_folder_button.setObjectName("Ghost")
        self.open_folder_button.setMinimumHeight(36)
        self.open_folder_button.clicked.connect(self.open_output_folder)
        _set_cursor(self.open_folder_button)
        head.addWidget(self.open_folder_button)
        layout.addLayout(head)

        stat_bar = QFrame()
        stat_bar.setObjectName("StatBar")
        stat_layout = QHBoxLayout(stat_bar)
        stat_layout.setContentsMargins(8, 10, 8, 10)
        stat_layout.setSpacing(4)
        self.stat_values: dict[str, QLabel] = {}
        stat_defs = (
            ("rows", "处理数据行"),
            ("deleted", "删除行数"),
            ("accepted", "写入 Accept"),
            ("elapsed", "耗时"),
        )
        for index, (key, label_text) in enumerate(stat_defs):
            block = QVBoxLayout()
            block.setSpacing(0)
            value = QLabel("—")
            value.setObjectName("StatValue")
            value.setAlignment(Qt.AlignCenter)
            label = QLabel(label_text)
            label.setObjectName("StatLabel")
            label.setAlignment(Qt.AlignCenter)
            block.addWidget(value)
            block.addWidget(label)
            stat_layout.addLayout(block, 1)
            self.stat_values[key] = value
            if index < len(stat_defs) - 1:
                line = QFrame()
                line.setFrameShape(QFrame.VLine)
                line.setFixedWidth(1)
                line.setStyleSheet("background: #E4EDF9; border: none;")
                stat_layout.addWidget(line)
        layout.addWidget(stat_bar)

        self.warning_box = QFrame()
        self.warning_box.setObjectName("WarningBox")
        warning_layout = QVBoxLayout(self.warning_box)
        warning_layout.setContentsMargins(11, 8, 11, 8)
        warning_layout.setSpacing(3)
        warning_title = QLabel("提示")
        warning_title.setObjectName("WarningTitle")
        warning_layout.addWidget(warning_title)
        self.warning_text = QLabel("")
        self.warning_text.setObjectName("WarningText")
        self.warning_text.setWordWrap(True)
        self.warning_text.setTextInteractionFlags(Qt.TextSelectableByMouse)
        warning_layout.addWidget(self.warning_text)
        self.warning_box.setVisible(False)
        layout.addWidget(self.warning_box)
        return card

    def _build_batch_result_card(self) -> QWidget:
        card = QFrame()
        card.setObjectName("Card")
        layout = QVBoxLayout(card)
        layout.setContentsMargins(22, 17, 22, 17)
        layout.setSpacing(9)

        head = QHBoxLayout()
        head.setSpacing(10)
        title = QLabel("批量处理结果")
        title.setObjectName("SuccessTitle")
        head.addWidget(title)
        self.batch_result_sub = QLabel("")
        self.batch_result_sub.setObjectName("SuccessSub")
        head.addWidget(self.batch_result_sub, 1)
        self.batch_open_folder_button = QPushButton("打开首个输出目录")
        self.batch_open_folder_button.setObjectName("Ghost")
        self.batch_open_folder_button.clicked.connect(self.open_output_folder)
        _set_cursor(self.batch_open_folder_button)
        head.addWidget(self.batch_open_folder_button)
        close_button = QPushButton("关闭")
        close_button.setObjectName("Quiet")
        close_button.clicked.connect(lambda: self.batch_result_card.setVisible(False))
        _set_cursor(close_button)
        head.addWidget(close_button)
        layout.addLayout(head)

        self.batch_result_list = QListWidget()
        self.batch_result_list.setObjectName("BatchResultList")
        self.batch_result_list.setMaximumHeight(170)
        layout.addWidget(self.batch_result_list)
        return card

    def _build_error_card(self) -> QWidget:
        card = QFrame()
        card.setObjectName("Card")
        layout = QVBoxLayout(card)
        layout.setContentsMargins(22, 16, 22, 16)
        layout.setSpacing(8)

        head = QHBoxLayout()
        title = QLabel("导出失败")
        title.setObjectName("ErrorTitle")
        head.addWidget(title)
        head.addStretch(1)
        details = QPushButton("查看技术详情")
        details.setObjectName("Quiet")
        details.clicked.connect(self._show_error_details)
        _set_cursor(details)
        head.addWidget(details)
        dismiss = QPushButton("关闭")
        dismiss.setObjectName("Ghost")
        dismiss.clicked.connect(lambda: self.error_card.setVisible(False))
        _set_cursor(dismiss)
        head.addWidget(dismiss)
        layout.addLayout(head)

        self.error_message = QLabel("")
        self.error_message.setObjectName("ErrorMessage")
        self.error_message.setWordWrap(True)
        self.error_message.setTextInteractionFlags(Qt.TextSelectableByMouse)
        layout.addWidget(self.error_message)
        return card

    # ------------------------------------------------------------------
    # 参数
    # ------------------------------------------------------------------
    def get_config(self) -> CleanerConfig:
        return CleanerConfig(
            supply_price=self.supply_spin.value(),
            activity_price=self.activity_spin.value(),
            low_price=self.low_spin.value(),
        )

    def get_activity_config(self) -> ActivityConfig:
        return ActivityConfig(
            col_c=self.act_col_c_edit.text().strip().upper() or "C",
            col_d=self.act_col_d_edit.text().strip().upper() or "D",
            c_threshold=self.act_c_threshold_spin.value(),
            c_replacement=self.act_c_replacement_spin.value(),
            d_value=self.act_d_value_spin.value(),
        )

    def reset_activity_config(self) -> None:
        self.act_col_c_edit.setText("C")
        self.act_col_d_edit.setText("D")
        self.act_c_threshold_spin.setValue(3.2)
        self.act_c_replacement_spin.setValue(3.2)
        self.act_d_value_spin.setValue(3000.0)
        self._log_settings_snapshot()

    def reset_config(self) -> None:
        self.supply_spin.setValue(11.0)
        self.activity_spin.setValue(3.2)
        self.low_spin.setValue(3.0)
        self._log_settings_snapshot()

    def _load_saved_settings(self) -> None:
        """启动时恢复上次保存的模式和参数；文件不存在时保持默认。"""
        path = self.settings_path
        if not path.is_file():
            return
        try:
            payload = json.loads(path.read_text(encoding="utf-8"))
            if not isinstance(payload, dict):
                raise ValueError("配置根节点不是对象")
            nuclear = payload.get("nuclear") or {}
            activity = payload.get("activity") or {}
            if not isinstance(nuclear, dict) or not isinstance(activity, dict):
                raise ValueError("配置节点不是对象")

            # 旧版设置里的五参数/列字母已废弃：核价参数直接重置为默认值。
            if payload.get("version") == SETTINGS_VERSION:
                self.supply_spin.setValue(float(nuclear.get("supply_price", 11.0)))
                self.activity_spin.setValue(float(nuclear.get("activity_price", 3.2)))
                self.low_spin.setValue(float(nuclear.get("low_price", 3.0)))
            else:
                self.reset_config()
                logger.info("检测到旧版配置，核价参数已重置为默认值：%s", path)

            self.act_col_c_edit.setText(str(activity.get("col_c") or "C"))
            self.act_col_d_edit.setText(str(activity.get("col_d") or "D"))
            self.act_c_threshold_spin.setValue(float(activity.get("c_threshold", 3.2)))
            self.act_c_replacement_spin.setValue(
                float(activity.get("c_replacement", 3.2))
            )
            self.act_d_value_spin.setValue(float(activity.get("d_value", 3000.0)))

            mode = str(payload.get("mode") or "nuclear")
            if mode in ("nuclear", "activity"):
                self._set_mode(mode, log=False)
            logger.info("已加载保存的参数：%s", path)
            self._append_log(f"已加载上次保存的参数：{path.name}")
        except (OSError, ValueError, TypeError) as exc:
            logger.warning("读取保存参数失败：%s（%s）", path, exc)

    def save_settings(self, _checked: bool = False, *, silent: bool = False) -> None:
        """把当前模式和两套参数保存为本地 JSON。"""
        payload = {
            "version": SETTINGS_VERSION,
            "mode": self._mode,
            "nuclear": asdict(self.get_config()),
            "activity": asdict(self.get_activity_config()),
        }
        try:
            self.settings_path.parent.mkdir(parents=True, exist_ok=True)
            temp_path = self.settings_path.with_name(self.settings_path.name + ".tmp")
            temp_path.write_text(
                json.dumps(payload, ensure_ascii=False, indent=2),
                encoding="utf-8",
            )
            os.replace(temp_path, self.settings_path)
            logger.info("参数已保存：%s", self.settings_path)
            self._append_log(f"参数已保存：{self.settings_path}")
            if hasattr(self, "save_settings_button") and not silent:
                self.save_settings_button.setText("已保存")
                QTimer.singleShot(
                    1800,
                    lambda: self.save_settings_button.setText("保存参数"),
                )
        except OSError as exc:
            logger.error("保存参数失败：%s", exc, exc_info=True)
            self._append_log(
                f"[警告] 保存参数失败：{exc}",
                to_file=False,
                level=logging.WARNING,
            )
            if not self._settings_save_error_shown and not silent:
                self._settings_save_error_shown = True
                QMessageBox.warning(
                    self,
                    "参数保存失败",
                    f"无法保存参数到：\n{self.settings_path}\n\n{exc}",
                )

    def _settings_summary(self) -> str:
        """用于日志审计的参数快照；只读取，不修改控件。"""
        if getattr(self, "_mode", "nuclear") == "activity":
            return (
                f"活动助手：C={self.act_col_c_edit.text().strip() or 'C'}，"
                f"D={self.act_col_d_edit.text().strip() or 'D'}；"
                f"C阈值={self.act_c_threshold_spin.value():g}；"
                f"C替换={self.act_c_replacement_spin.value():g}；"
                f"D值={self.act_d_value_spin.value():g}"
            )
        return (
            f"核价助手：供货价={self.supply_spin.value():g}；"
            f"活动价={self.activity_spin.value():g}；"
            f"低价={self.low_spin.value():g}"
        )

    def _log_settings_snapshot(self) -> None:
        if not hasattr(self, "log_view"):
            return
        self._append_log(f"参数快照：{self._settings_summary()}")

    def _validated_config(self) -> CleanerConfig | None:
        config = self.get_config()
        try:
            config.resolve()
        except (CleanerError, ValueError) as exc:
            QMessageBox.warning(self, "参数错误", str(exc))
            return None
        return config

    # ------------------------------------------------------------------
    # 导入
    # ------------------------------------------------------------------
    def choose_file(self) -> None:
        if self._processing:
            return
        if self._mode == "activity":
            self.choose_batch_files()
            return
        start_dir = ""
        if self.selected_file is not None:
            start_dir = str(self.selected_file.parent)
        path, _ = QFileDialog.getOpenFileName(
            self,
            "选择要清洗的 Excel 文件",
            start_dir,
            "Excel 工作簿 (*.xlsx);;所有文件 (*.*)",
        )
        if path:
            self.load_file(path)

    def choose_batch_files(self) -> None:
        if self._processing:
            return
        start_dir = ""
        if self._batch_files:
            start_dir = str(self._batch_files[0].parent)
        elif self.selected_file is not None:
            start_dir = str(self.selected_file.parent)
        paths, _ = QFileDialog.getOpenFileNames(
            self,
            "批量选择 Excel 文件",
            start_dir,
            "Excel 工作簿 (*.xlsx);;所有文件 (*.*)",
        )
        if paths:
            self._add_files(paths)

    def _on_dropped_paths(self, paths: list[str]) -> None:
        if self._processing:
            return
        self._add_files(paths)

    def _on_dropped_path(self, path: str) -> None:
        if self._processing:
            return
        self._add_files([path])

    def _add_files(self, paths: list[str]) -> None:
        """批量导入。活动模式先校验 C/D 表头，错误逐文件弹窗指出列名。"""
        added: list[Path] = []
        errors: list[str] = []
        activity_config = self.get_activity_config() if self._mode == "activity" else None
        for raw in paths:
            candidate = Path(raw).expanduser()
            if candidate.suffix.lower() != ".xlsx":
                errors.append(f"{candidate.name}：仅支持 .xlsx 文件")
                continue
            if not candidate.exists() or not candidate.is_file():
                errors.append(f"{candidate.name}：文件不存在或无法读取")
                continue
            try:
                candidate = candidate.resolve()
            except OSError:
                pass
            if candidate in self._batch_files:
                continue
            if self._mode == "activity":
                try:
                    header_errors = validate_activity_headers(
                        candidate, activity_config
                    )
                except ActivityError as exc:
                    errors.append(str(exc))
                    continue
                if header_errors:
                    errors.extend(header_errors)
                    continue
            added.append(candidate)

        if added:
            self._batch_files.extend(added)
            if self.selected_file is None:
                self.selected_file = self._batch_files[0]
                self._target_ok = True
            self._refresh_batch_ui()
            self._append_log(
                f"批量导入 {len(added)} 个文件，共 {len(self._batch_files)} 个。"
            )
            if self._mode == "activity":
                self._append_log(f"活动参数快照：{self._settings_summary()}")
        if errors:
            message = "\n".join(errors[:10])
            if len(errors) > 10:
                message += f"\n…另有 {len(errors) - 10} 个文件未导入"
            QMessageBox.warning(self, "批量导入有文件未通过校验", message)
            self._show_file_error("部分文件未导入：\n" + message)
            self._append_log("[错误] 批量导入校验未通过：" + message, level=logging.ERROR)

    def _refresh_batch_ui(self) -> None:
        count = len(self._batch_files)
        self.file_list.clear()
        for path in self._batch_files:
            self.file_list.addItem(path.name)
            self.file_list.item(self.file_list.count() - 1).setToolTip(str(path))
        has_batch = count > 0
        self.file_list.setVisible(has_batch)
        self.batch_actions.setVisible(has_batch)
        self.batch_count_label.setText(
            f"已选择 {count} 个文件" if has_batch else "尚未选择文件"
        )
        self.file_info.setVisible(
            self.selected_file is not None and not has_batch and self._mode == "nuclear"
        )
        if has_batch:
            self.drop_area.set_files_loaded(count)
        is_activity = self._mode == "activity"
        self._sync_output_ui()
        self.batch_output_hint.setVisible(has_batch or is_activity)
        self.export_button.setText(
            f"批量导出（{count} 个文件）" if has_batch else "导出表格"
        )
        self.export_button.setEnabled(
            has_batch if (is_activity or has_batch) else (
                self.selected_file is not None and self._target_ok
            )
        )

    def _is_batch_context(self) -> bool:
        """当前是否处于批量导出场景：活动模式或已导入批量文件列表。"""
        return bool(self._batch_files) or self._mode == "activity"

    def _batch_default_output_dir(self) -> Path | None:
        """批量文件全部在同一文件夹时返回该目录；跨目录时返回 None。"""
        if not self._batch_files:
            return None
        parents = {path.parent for path in self._batch_files}
        if len(parents) == 1:
            return next(iter(parents))
        return None

    def _sync_output_ui(self) -> None:
        """按当前模式同步“导出位置”的标签、内容、提示与可用状态。"""
        if self._is_batch_context():
            self.output_label.setText("导出位置（批量输出目录）")
            self.output_label.setToolTip(
                "批量输出会统一保存到这个文件夹；留空时保存到各源文件所在目录"
            )
            self.output_edit.setPlaceholderText(
                "选择统一导出目录；留空则保存到各源文件所在目录"
            )
            self.browse_output_button.setText("选择导出目录")
            self.batch_output_hint.setVisible(True)
            if not self._batch_files:
                self.output_edit.clear()
                self.output_edit.setToolTip("")
                editable = False
            else:
                current_text = self.output_edit.text().strip()
                current_path = Path(current_text).expanduser() if current_text else None
                # 从单文件模式切换过来时，输入框里可能是具体的 .xlsx 文件路径，
                # 批量模式下应重置为目录而不是让用户误以为可以填文件名。
                need_default = not current_text or (
                    current_path is not None
                    and current_path.suffix.lower() == ".xlsx"
                )
                if need_default:
                    default_dir = self._batch_default_output_dir()
                    if default_dir is not None:
                        self._set_output_path(default_dir)
                    else:
                        self.output_edit.clear()
                        self.output_edit.setToolTip("")
                editable = True
        else:
            self.output_label.setText("导出位置（单文件）")
            self.output_label.setToolTip("单文件核价模式可自定义导出路径")
            self.output_edit.setPlaceholderText(
                "导入文件后自动生成，或点击“更改导出路径”指定目录"
            )
            self.browse_output_button.setText("更改导出路径")
            self.batch_output_hint.setVisible(False)
            if self.selected_file is None:
                self.output_edit.clear()
                self.output_edit.setToolTip("")
                editable = False
            else:
                current_text = self.output_edit.text().strip()
                current_path = Path(current_text).expanduser() if current_text else None
                if not current_text or (current_path is not None and current_path.is_dir()):
                    self._set_default_output_path()
                editable = self._target_ok

        editable = editable and not self._processing
        self.output_label.setVisible(True)
        self.output_edit.setVisible(True)
        self.browse_output_button.setVisible(True)
        self.output_edit.setEnabled(editable)
        self.browse_output_button.setEnabled(editable)

    def _remove_selected_files(self) -> None:
        if self._processing:
            return
        rows = sorted(
            {index.row() for index in self.file_list.selectedIndexes()},
            reverse=True,
        )
        for row in rows:
            if 0 <= row < len(self._batch_files):
                self._batch_files.pop(row)
        if self._batch_files:
            self.selected_file = self._batch_files[0]
            self._target_ok = True
        else:
            self.selected_file = None
            self._target_ok = False
            self.last_output = None
            self.drop_area.reset_display()
        self._refresh_batch_ui()

    def clear_batch_files(self) -> None:
        if self._processing:
            return
        self._batch_files.clear()
        self.selected_file = None
        self._target_ok = False
        self.last_output = None
        self.drop_area.reset_display()
        self._refresh_batch_ui()
        self._reset_result_area()
        self._append_log("已清空批量文件列表。")

    def load_file(self, path: str | os.PathLike) -> bool:
        """载入并校验文件。返回是否成功。供拖拽、对话框和测试调用。"""
        if self._mode == "activity":
            before = len(self._batch_files)
            self._add_files([str(path)])
            return len(self._batch_files) > before
        if self._batch_files:
            self._batch_files.clear()
            self._refresh_batch_ui()
        candidate = Path(path).expanduser()
        self.file_error.setVisible(False)
        self.file_warning.setVisible(False)

        if candidate.suffix.lower() != ".xlsx":
            self._clear_file_selection()
            self._show_file_error(
                "仅支持 .xlsx 格式。.xls 或 CSV 文件请先在 Excel/WPS 中另存为 .xlsx。"
            )
            return False
        if not candidate.exists() or not candidate.is_file():
            self._clear_file_selection()
            self._show_file_error(f"文件不存在或无法读取：\n{candidate}")
            return False
        try:
            candidate = candidate.resolve()
        except OSError:
            pass

        try:
            size = candidate.stat().st_size
        except OSError as exc:
            self._clear_file_selection()
            self._show_file_error(f"无法读取文件信息：{exc}")
            return False
        if size == 0:
            self._clear_file_selection()
            self._show_file_error("文件是空的（0 字节），无法处理。")
            return False

        try:
            sheet_names = _peek_sheet_names(candidate)
        except (zipfile.BadZipFile, KeyError, ElementTree.ParseError, ValueError, OSError) as exc:
            self._clear_file_selection()
            self._show_file_error(
                "文件不是有效的 .xlsx 工作簿，可能已损坏，或实际是 .xls 文件。\n"
                f"详细信息：{exc}"
            )
            return False

        target_ok = True
        warning_text = ""
        header_warning = ""
        if len(sheet_names) >= 3:
            target_name = sheet_names[2]
            target_position = 3
            if target_name.strip().casefold() != TARGET_SHEET_NAME.casefold():
                warning_text = (
                    f"将按要求处理第 3 个工作表“{target_name}”（表名不是 Template），"
                    "请确认是否正确。"
                )
        elif any(name.strip().casefold() == TARGET_SHEET_NAME.casefold() for name in sheet_names):
            target_name = next(
                name for name in sheet_names
                if name.strip().casefold() == TARGET_SHEET_NAME.casefold()
            )
            target_position = sheet_names.index(target_name) + 1
            warning_text = (
                f"工作簿只有 {len(sheet_names)} 个工作表，将回退处理名为 "
                f"“{target_name}”的工作表。"
            )
        else:
            target_ok = False
            target_name = "未找到"
            target_position = 0

        header_error = ""
        header_info = ""
        if target_ok:
            layout, header_error = _inspect_nuclear_header(candidate, target_position)
            if layout is not None:
                header_info = (
                    f"表头第 {layout.header_row} 行 · 价格列 "
                    f"{layout.col_i_letter}/{layout.col_j_letter} · 动作列 "
                    f"{layout.col_l_letter} · 数据第 {layout.data_start_row} 行起"
                )
            elif header_error:
                target_ok = False

        self.selected_file = candidate
        self._target_ok = target_ok
        self.last_output = None
        self.drop_area.set_file_loaded(candidate.name)
        self.file_info.setVisible(True)
        self.file_name_label.setText(candidate.name)
        self.file_name_label.setToolTip(str(candidate))
        meta = f"{_format_size(size)}  ·  {len(sheet_names)} 个工作表"
        if target_ok:
            meta += f"  ·  目标：第 {target_position} 个（{target_name}）"
            if header_info:
                meta += f"  ·  {header_info}"
        self.file_meta_label.setText(meta)
        self.file_meta_label.setToolTip(str(candidate))
        self.file_info.setToolTip(str(candidate))

        if not target_ok:
            if header_error:
                self._show_file_error(f"表头校验失败，无法处理该文件：\n{header_error}")
            else:
                self._show_file_error(
                    f"工作簿只有 {len(sheet_names)} 个工作表，且找不到 Template，"
                    "无法确定处理目标。请确认文件是否选错。"
                )
            self.export_button.setEnabled(False)
        elif warning_text:
            self.file_warning.setText("注意：" + warning_text)
            self.file_warning.setVisible(True)
            self.export_button.setEnabled(True)
        else:
            self.export_button.setEnabled(True)

        self._reset_result_area()
        self.log_view.clear()
        self._last_logged_message = ""
        self._append_log(f"已导入文件：{candidate.name}")
        self._append_log(f"参数快照（导入后）：{self._settings_summary()}")
        if warning_text:
            self._append_log(f"[提示] {warning_text}")
        self._set_default_output_path()
        self.output_edit.setEnabled(target_ok)
        self.browse_output_button.setEnabled(target_ok)
        return target_ok

    def _clear_file_selection(self) -> None:
        self.selected_file = None
        self._target_ok = False
        self.last_output = None
        self._batch_files = []
        self.file_list.clear()
        self.file_list.setVisible(False)
        self.batch_actions.setVisible(False)
        self.batch_count_label.setText("尚未选择文件")
        self.drop_area.reset_display()
        self.file_info.setVisible(False)
        self.file_error.setVisible(False)
        self.file_warning.setVisible(False)
        self.output_edit.clear()
        self._sync_output_ui()
        self.export_button.setEnabled(False)

    def _show_file_error(self, message: str) -> None:
        self.file_error.setText(message)
        self.file_error.setVisible(True)

    def _set_default_output_path(self) -> None:
        if self.selected_file is None:
            self.output_edit.clear()
            return
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        base = self.selected_file.parent / f"{self.selected_file.stem}_cleaned_{stamp}.xlsx"
        candidate = base
        counter = 2
        while candidate.exists():
            candidate = base.with_name(f"{base.stem}_{counter}{base.suffix}")
            counter += 1
        self._set_output_path(candidate)

    def _set_output_path(self, path: Path) -> None:
        self.output_edit.setText(str(path))
        self.output_edit.setToolTip(str(path))
        self.output_edit.setCursorPosition(0)

    def choose_output_path(self) -> None:
        """选择导出目录。

        修复点：
        1. 明确父窗口为 self，避免对话框跑到主窗口后面看起来像“卡死”；
        2. 使用 Qt 非原生目录选择器，绕开部分 Windows 外壳扩展导致的卡死；
        3. 整个对话框调用包在 try/except 中，异常写入诊断日志并给出中文提示；
        4. 单文件模式保留当前文件名、只替换目录；批量/活动模式选择统一输出目录。
        """
        if self._processing:
            return
        if self.selected_file is None and not self._batch_files:
            return
        base_file = self.selected_file or self._batch_files[0]
        is_batch = self._is_batch_context()

        current_text = self.output_edit.text().strip()
        current_path = Path(current_text).expanduser() if current_text else None
        if is_batch:
            if current_path is not None and current_path.is_dir():
                initial_dir = current_path
            else:
                initial_dir = self._batch_default_output_dir() or base_file.parent
            filename = ""
        else:
            if current_path is not None and current_path.name.lower().endswith(".xlsx"):
                filename = current_path.name
            else:
                filename = f"{base_file.stem}_cleaned.xlsx"

            if current_path is not None and current_path.parent.exists():
                initial_dir = current_path.parent
            else:
                initial_dir = base_file.parent

        logger.info("打开导出目录选择框：initial=%s", initial_dir)
        self._append_log("正在打开导出目录选择框…")
        try:
            options = QFileDialog.Options()
            options |= QFileDialog.ShowDirsOnly
            # 非原生对话框更可控，也避免部分 Windows 机器上 getExistingDirectory
            # 被第三方外壳扩展拖死。
            options |= QFileDialog.DontUseNativeDialog
            selected = QFileDialog.getExistingDirectory(
                self,
                "选择导出目录" if is_batch else "更改导出路径",
                str(initial_dir),
                options,
            )
        except Exception as exc:
            logger.exception("打开导出目录选择框失败")
            QMessageBox.warning(
                self,
                "无法打开目录选择框",
                f"选择导出目录时发生错误：\n{exc}\n\n"
                f"诊断日志：{APP_LOG_FILE or '未生成'}",
            )
            self._append_log(f"[错误] 无法打开导出目录选择框：{exc}")
            return None

        if not selected:
            logger.info("用户取消了导出目录选择")
            self._append_log("[信息] 已取消更改导出路径")
            return None

        selected_dir = Path(selected)
        if not selected_dir.is_dir():
            QMessageBox.warning(self, "目录不可用", f"选择的路径不是文件夹：\n{selected_dir}")
            self._append_log(f"[错误] 选择的路径不是文件夹：{selected_dir}")
            return None

        if is_batch:
            try:
                ensure_output_writable(selected_dir / ".excel-cleaner-perm-check.xlsx")
            except CleanerError as exc:
                QMessageBox.warning(self, "导出位置不可写", str(exc))
                self._append_log(f"[错误] 批量导出位置不可写：{exc}")
                return None
            self._set_output_path(selected_dir)
            logger.info("批量导出目录已更新：%s", selected_dir)
            self._append_log(f"批量导出位置已更新：{selected_dir}")
            return

        output = selected_dir / filename
        if not output.name.lower().endswith(".xlsx"):
            output = output.with_suffix(".xlsx")
        if output.resolve() == self.selected_file.resolve():
            QMessageBox.warning(
                self,
                "不能覆盖源文件",
                "导出位置不能与源文件相同。请换一个文件夹或修改文件名，以保留原始表格。",
            )
            self._append_log("[警告] 导出位置与源文件相同，已取消")
            return None

        self._set_output_path(output)
        logger.info("导出路径已更新：%s", output)
        self._append_log(f"导出位置已更新：{output}")

    # ------------------------------------------------------------------
    # 导出流程
    # ------------------------------------------------------------------
    def _on_export_clicked(self) -> None:
        if self._processing:
            return
        if self._update_downloading:
            QMessageBox.information(
                self, "正在下载更新", "正在下载新版本，请等待下载完成后再导出。"
            )
            return
        if self._mode == "activity" or self._batch_files:
            self.start_batch_export()
            return
        if self.selected_file is None or not self._target_ok:
            self._show_file_error("请先导入包含第 3 个工作表（Template）的 .xlsx 文件。")
            return
        if self._validated_config() is None:
            return

        raw_path = self.output_edit.text().strip()
        if not raw_path:
            self._show_file_error("请先选择导出位置。")
            return
        output = Path(raw_path).expanduser()

        if output.suffix.lower() != ".xlsx":
            self._show_file_error("导出文件必须使用 .xlsx 扩展名。")
            return
        if output.resolve() == self.selected_file.resolve():
            self._show_file_error("导出位置不能与源文件相同，请另选文件名以保留原文件。")
            return
        if not output.parent.exists():
            self._show_file_error(f"导出文件夹不存在：{output.parent}")
            return
        if output.exists():
            answer = QMessageBox.question(
                self,
                "覆盖已有文件",
                f"导出位置已存在文件：\n{output}\n\n是否覆盖？",
                QMessageBox.Yes | QMessageBox.No,
                QMessageBox.No,
            )
            if answer != QMessageBox.Yes:
                return

        self.start_export(output)

    def start_batch_export(self) -> bool:
        """启动批量处理；活动助手和核价助手都复用这里的线程与停止逻辑。"""
        if self._processing:
            return False
        if self._update_downloading:
            QMessageBox.information(
                self, "正在下载更新", "正在下载新版本，请等待下载完成后再导出。"
            )
            return False
        if not self._batch_files:
            self._show_file_error("请先导入至少一个 .xlsx 文件。")
            return False

        nuclear_config: CleanerConfig | None = None
        activity_config: ActivityConfig | None = None
        if self._mode == "activity":
            activity_config = self.get_activity_config()
            try:
                activity_config.resolve()
            except (ActivityError, ValueError) as exc:
                QMessageBox.warning(self, "活动参数错误", str(exc))
                return False
            errors: list[str] = []
            for path in self._batch_files:
                try:
                    errors.extend(validate_activity_headers(path, activity_config))
                except ActivityError as exc:
                    errors.append(str(exc))
            if errors:
                message = "\n".join(errors[:10])
                QMessageBox.warning(self, "批量文件校验失败", message)
                self._show_file_error(message)
                return False
        else:
            nuclear_config = self._validated_config()
            if nuclear_config is None:
                return False

        raw_output_dir = self.output_edit.text().strip()
        output_dir: Path | None = None
        if raw_output_dir:
            candidate_dir = Path(raw_output_dir).expanduser()
            if candidate_dir.is_file() or candidate_dir.suffix.lower() == ".xlsx":
                message = "批量导出位置需要填写文件夹，而不是文件。请点击“选择导出目录”重新选择。"
                self._show_file_error(message)
                QMessageBox.warning(self, "导出位置不可用", message)
                self._append_log(f"[错误] {message}")
                return False
            if not candidate_dir.exists() or not candidate_dir.is_dir():
                message = f"导出文件夹不存在：{candidate_dir}"
                self._show_file_error(message)
                QMessageBox.warning(self, "导出位置不可用", message)
                self._append_log(f"[错误] {message}")
                return False
            try:
                candidate_dir = candidate_dir.resolve()
                ensure_output_writable(candidate_dir / ".excel-cleaner-perm-check.xlsx")
            except CleanerError as exc:
                self._show_file_error(str(exc))
                QMessageBox.warning(self, "导出位置不可写", str(exc))
                self._append_log(f"[错误] 批量导出位置不可写：{exc}")
                return False
            output_dir = candidate_dir

        self.file_error.setVisible(False)
        self.result_card.setVisible(False)
        self.batch_result_card.setVisible(False)
        self.error_card.setVisible(False)
        self.progress_bar.setValue(0)
        self.progress_percent.setText("0%")
        self.progress_status.setText("准备批量处理…")
        self.last_output = None
        self._batch_results = []
        self._stop_requested = False
        self._last_error_detail = ""
        self._stop_event = threading.Event()
        self._append_log(
            f"批量任务开始：{self._mode}，共 {len(self._batch_files)} 个文件"
        )
        if output_dir is not None:
            self._append_log(f"批量导出目录：{output_dir}")
        else:
            self._append_log("批量导出目录：未指定，使用各源文件所在目录")
        self._processing = True
        self._set_controls_enabled(False)
        self.stop_button.setText("停止处理")
        self.stop_button.setEnabled(True)

        self._thread = QThread(self)
        self._worker = BatchWorker(
            list(self._batch_files),
            self._mode,
            nuclear_config,
            activity_config,
            self._stop_event,
            output_dir,
        )
        self._worker.moveToThread(self._thread)
        self._thread.started.connect(self._worker.run)
        self._worker.progressChanged.connect(self._on_progress)
        self._worker.fileFinished.connect(self._on_batch_file_finished)
        self._worker.completed.connect(self._on_batch_completed)
        self._worker.finished.connect(self._thread.quit)
        self._worker.finished.connect(self._worker.deleteLater)
        self._thread.finished.connect(self._on_thread_finished)
        self._thread.finished.connect(self._thread.deleteLater)
        self._thread.start()
        return True

    def start_export(
        self,
        output_path: str | os.PathLike,
        config: CleanerConfig | None = None,
    ) -> bool:
        """启动后台清洗。测试可直接调用，不经过保存对话框。"""
        if self._processing:
            return False
        if self._update_downloading:
            QMessageBox.information(
                self, "正在下载更新", "正在下载新版本，请等待下载完成后再导出。"
            )
            return False
        if self.selected_file is None or not self._target_ok:
            self._show_file_error("请先导入有效的 .xlsx 文件。")
            return False

        output = Path(output_path).expanduser()
        if output.suffix.lower() != ".xlsx":
            self._show_file_error("导出文件必须使用 .xlsx 扩展名。")
            return False
        if output.resolve() == self.selected_file.resolve():
            self._show_file_error("导出位置不能与源文件相同。")
            return False
        if not output.parent.exists():
            self._show_file_error(f"导出文件夹不存在：{output.parent}")
            return False

        if config is None:
            config = self.get_config()
        try:
            config.resolve()
            # 启动线程前先做一次权限预检查，让用户立即看到友好提示，
            # 而不是等清洗结束后才在保存阶段失败。
            ensure_output_writable(output)
        except ValueError as exc:
            QMessageBox.warning(self, "参数错误", str(exc))
            return False
        except CleanerError as exc:
            self._show_file_error(str(exc))
            QMessageBox.warning(self, "导出位置不可写", str(exc))
            return False

        self.file_error.setVisible(False)
        self.result_card.setVisible(False)
        self.batch_result_card.setVisible(False)
        self.error_card.setVisible(False)
        self.progress_bar.setValue(0)
        self.progress_percent.setText("0%")
        self.progress_status.setText("准备处理…")
        self.last_output = None
        self._stop_requested = False
        self._last_error_detail = ""
        self._stop_event = threading.Event()
        logger.info(
            "开始导出 | input=%s | output=%s | config=%s",
            self.selected_file,
            output,
            config,
        )
        self._append_log("开始清洗，正在准备…")
        self._processing = True
        self._set_controls_enabled(False)
        self.stop_button.setText("停止处理")
        self.stop_button.setEnabled(True)

        self._thread = QThread(self)
        self._worker = ExportWorker(
            self.selected_file, output, config, self._stop_event
        )
        self._worker.moveToThread(self._thread)
        self._thread.started.connect(self._worker.run)
        self._worker.progressChanged.connect(self._on_progress)
        self._worker.succeeded.connect(self._on_success)
        self._worker.failed.connect(self._on_failure)
        self._worker.interrupted.connect(self._on_interrupted)
        self._worker.finished.connect(self._thread.quit)
        self._worker.finished.connect(self._worker.deleteLater)
        self._thread.finished.connect(self._on_thread_finished)
        self._thread.finished.connect(self._thread.deleteLater)
        self._thread.start()
        return True

    @pyqtSlot(int, str)
    def _on_progress(self, percent: int, message: str) -> None:
        percent = max(0, min(100, int(percent)))
        self.progress_bar.setValue(percent)
        self.progress_percent.setText(f"{percent}%")
        self.progress_status.setText(message)
        if message and message != self._last_logged_message:
            self._last_logged_message = message
            # 核心模块已经用 logging 记录了同一条进度，这里只更新界面，避免重复写文件。
            self._append_log(message, to_file=False)

    @pyqtSlot(object)
    def _on_success(self, result: CleanResult) -> None:
        self.last_output = Path(result.output_path)
        self.progress_bar.setValue(100)
        self.progress_percent.setText("100%")
        self.progress_status.setText("清洗完成，文件已保存。")
        self.result_card.setVisible(True)
        self.batch_result_card.setVisible(False)
        self.error_card.setVisible(False)

        self.result_sub.setText(
            f"工作表：第 {result.sheet_position} 个 · {result.sheet_name}    "
            f"表头第 {result.header_row} 行 · 价格列 "
            f"{result.col_i_letter}/{result.col_j_letter} · 动作列 "
            f"{result.col_l_letter}    "
            f"数据行 {result.data_rows_before} → {result.data_rows_after}"
        )
        self.stat_values["rows"].setText(str(result.data_rows_before))
        self.stat_values["deleted"].setText(str(result.deleted_rows))
        self.stat_values["accepted"].setText(str(result.accept_rows))
        self.stat_values["elapsed"].setText(f"{result.elapsed_seconds:.2f}s")
        self._append_log(
            f"完成：删除 {result.deleted_rows} 行（供货价/活动价规则 "
            f"{result.deleted_condition_rows} 行，低价规则 "
            f"{result.deleted_low_price_rows} 行），写入 Accept "
            f"{result.accept_rows} 行，耗时 {result.elapsed_seconds:.2f}s"
        )

        warnings = list(result.warnings)
        if warnings:
            self.warning_text.setText("•  " + "\n•  ".join(warnings))
            self.warning_box.setVisible(True)
            for warning in warnings:
                self._append_log(f"[提示] {warning}")
        else:
            self.warning_box.setVisible(False)

        self._append_log(f"导出文件：{result.output_path}")
        self.exportFinished.emit(True)
        QTimer.singleShot(80, self._scroll_to_result)

    @pyqtSlot(str, str)
    def _on_failure(self, message: str, detail: str) -> None:
        self._last_error_detail = detail
        logger.error("处理失败：%s\n%s", message, detail)
        self.progress_status.setText("处理失败，未保存文件。")
        self.result_card.setVisible(False)
        self.batch_result_card.setVisible(False)
        self.error_card.setVisible(True)
        self.error_message.setText(message)
        self._append_log(f"[错误] {message}", to_file=False, level=logging.ERROR)
        self.exportFinished.emit(False)
        if "写入权限" in message:
            QMessageBox.warning(self, "导出位置不可写", message)
        QTimer.singleShot(80, self._scroll_to_error)

    @pyqtSlot(str, bool, str)
    def _on_batch_file_finished(self, path: str, ok: bool, message: str) -> None:
        name = Path(path).name
        if ok:
            self._append_log(f"批量文件完成：{name}")
        else:
            self._last_error_detail = message
            self._append_log(f"[错误] 批量文件失败：{name} · {message}", level=logging.ERROR)

    @pyqtSlot(object)
    def _on_batch_completed(self, summary: BatchSummary) -> None:
        results = list(summary.results)
        self._batch_results = results
        successes = [item for item in results if item.ok]
        failures = [item for item in results if not item.ok]
        if successes:
            self.last_output = successes[0].output_path
        self.batch_result_list.clear()
        for item in results:
            paths = item.output_paths or ([item.output_path] if item.output_path else [])
            if item.ok:
                prefix = "✓"
                if len(paths) > 1:
                    text = (
                        f"{item.input_path.name}  →  已拆分为 {len(paths)} 个文件"
                        f"（{paths[0].name} … {paths[-1].name}）"
                    )
                else:
                    text = f"{item.input_path.name}  →  {paths[0].name}"
                color = QColor("#15803D")
            else:
                prefix = "✗"
                text = f"{item.input_path.name}  ·  {item.message}"
                color = QColor("#B91C1C")
            entry = QListWidgetItem(f"{prefix}  {text}")
            entry.setToolTip("\n".join(str(path) for path in paths) if item.ok else item.message)
            entry.setForeground(color)
            self.batch_result_list.addItem(entry)

        total = len(self._batch_files)
        if summary.interrupted:
            self.progress_status.setText("批量处理已中止，未处理剩余文件。")
            self.batch_result_sub.setText(
                f"已中止 · 完成 {len(results)}/{total} 个；成功 {len(successes)}，失败 {len(failures)}"
            )
            self._append_log(
                f"[警告] 批量任务已中止：成功 {len(successes)}，失败 {len(failures)}，"
                f"耗时 {summary.elapsed_seconds:.2f}s"
            )
            QMessageBox.information(
                self,
                "批量处理已中止",
                "已中止批量处理，未处理剩余文件。\n已完成的结果见列表。",
            )
        else:
            self.progress_bar.setValue(100)
            self.progress_percent.setText("100%")
            self.progress_status.setText(
                "批量处理完成。"
                if not failures
                else f"批量处理完成：{len(failures)} 个文件失败。"
            )
            self.batch_result_sub.setText(
                f"共 {total} 个 · 成功 {len(successes)} · 失败 {len(failures)} · "
                f"{summary.elapsed_seconds:.2f}s"
            )
            self._append_log(
                f"批量任务结束：成功 {len(successes)}，失败 {len(failures)}，"
                f"耗时 {summary.elapsed_seconds:.2f}s"
            )

        self.batch_result_card.setVisible(bool(results))
        self.result_card.setVisible(False)
        self.error_card.setVisible(False)
        if failures:
            detail = "\n".join(
                f"· {item.input_path.name}：{item.message}" for item in failures[:8]
            )
            if len(failures) > 8:
                detail += f"\n…另有 {len(failures) - 8} 个失败文件"
            QMessageBox.warning(
                self,
                "批量处理有文件失败",
                f"{len(failures)} 个文件未处理成功：\n{detail}",
            )
        self.exportFinished.emit(not summary.interrupted and not failures)
        QTimer.singleShot(80, self._scroll_to_batch_result)

    @pyqtSlot()
    def _on_interrupted(self) -> None:
        self.progress_bar.setValue(0)
        self.progress_percent.setText("0%")
        self.progress_status.setText("处理已中止，未保存任何更改。")
        self.result_card.setVisible(False)
        self.batch_result_card.setVisible(False)
        self.error_card.setVisible(False)
        self._append_log(
            "[警告] 用户手动中止了任务",
            to_file=False,
            level=logging.WARNING,
        )
        self.exportFinished.emit(False)
        QMessageBox.information(
            self,
            "处理已中止",
            "处理已中止，未保存任何更改。\n\n您可以直接修改参数后重新导出。",
        )

    @pyqtSlot()
    def _on_thread_finished(self) -> None:
        self._thread = None
        self._worker = None
        self._processing = False
        self._stop_requested = False
        self._stop_event.clear()
        self.stop_button.setText("停止处理")
        self.stop_button.setEnabled(False)
        self._set_controls_enabled(True)
        if self._mode == "activity":
            self.export_button.setEnabled(bool(self._batch_files))
        else:
            self.export_button.setEnabled(
                bool(self._batch_files)
                or (self.selected_file is not None and self._target_ok)
            )

    def _on_stop_clicked(self) -> None:
        if not self._processing or self._stop_requested:
            return
        answer = QMessageBox.question(
            self,
            "停止处理",
            "确定要中止当前的清洗任务吗？",
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.No,
        )
        if answer != QMessageBox.Yes:
            return
        self._stop_requested = True
        self._stop_event.set()
        self.stop_button.setText("正在停止…")
        self.stop_button.setEnabled(False)
        self.progress_status.setText("正在停止，请稍候…")
        logger.warning("用户请求中止清洗任务")
        self._append_log("[信息] 正在停止任务，请稍候…")

    def _set_controls_enabled(self, enabled: bool) -> None:
        self.drop_area.setEnabled(enabled)
        self.change_button.setEnabled(enabled)
        self.batch_import_button.setEnabled(enabled)
        self.file_list.setEnabled(enabled)
        self.remove_file_button.setEnabled(enabled)
        self.clear_files_button.setEnabled(enabled)
        for button in self.mode_buttons.values():
            button.setEnabled(enabled)
        self.supply_spin.setEnabled(enabled)
        self.activity_spin.setEnabled(enabled)
        self.low_spin.setEnabled(enabled)
        self.act_col_c_edit.setEnabled(enabled)
        self.act_col_d_edit.setEnabled(enabled)
        self.act_c_threshold_spin.setEnabled(enabled)
        self.act_c_replacement_spin.setEnabled(enabled)
        self.act_d_value_spin.setEnabled(enabled)
        self.reset_settings_button.setEnabled(enabled)
        self.reset_activity_button.setEnabled(enabled)
        output_editable = bool(self._batch_files) or (
            self._mode != "activity"
            and self.selected_file is not None
            and self._target_ok
        )
        self.output_edit.setEnabled(enabled and output_editable)
        self.browse_output_button.setEnabled(enabled and output_editable)
        self.export_button.setEnabled(
            enabled and (
                bool(self._batch_files)
                or (self.selected_file is not None and self._target_ok)
            )
        )
        self.stop_button.setEnabled(not enabled and self._processing)
        self.update_button.setEnabled(
            enabled and self._update_info is not None and not self._update_downloading
        )

    def _scroll_to_result(self) -> None:
        self.result_card.setFocus()
        self._scroll.ensureWidgetVisible(self.result_card, 0, 24)

    def _scroll_to_batch_result(self) -> None:
        self.batch_result_card.setFocus()
        self._scroll.ensureWidgetVisible(self.batch_result_card, 0, 24)

    def _scroll_to_progress(self) -> None:
        # 进度卡常驻底部，无需滚动；保留方法以兼容旧调用点。
        return

    def _scroll_to_error(self) -> None:
        self._scroll.ensureWidgetVisible(self.error_card, 0, 24)

    # ------------------------------------------------------------------
    # 日志与诊断包
    # ------------------------------------------------------------------
    def _append_log(
        self,
        message: str,
        *,
        to_file: bool = True,
        level: int = logging.INFO,
    ) -> None:
        stamp = datetime.now().strftime("%H:%M:%S")
        self.log_view.appendPlainText(f"[{stamp}] {message}")
        scrollbar = self.log_view.verticalScrollBar()
        scrollbar.setValue(scrollbar.maximum())
        if to_file:
            logger.log(level, message)

    def clear_log(self) -> None:
        self.log_view.clear()
        self._last_logged_message = ""

    def export_diagnostic_bundle(self) -> Path | None:
        """导出最新日志、当前配置和环境信息为 zip 诊断包。"""
        try:
            setup_logging()
            flush_logging_handlers()
            log_dir = (
                APP_LOG_FILE.parent
                if APP_LOG_FILE is not None
                else APP_BASE_DIR / "logs"
            )
            default_path = log_dir / (
                f"diagnostics_{datetime.now().strftime('%Y%m%d_%H%M%S')}.zip"
            )
            selected, _ = QFileDialog.getSaveFileName(
                self,
                "保存诊断包",
                str(default_path),
                "ZIP 压缩包 (*.zip)",
            )
        except Exception as exc:
            logger.exception("打开诊断包保存对话框失败")
            QMessageBox.warning(
                self,
                "无法打开保存对话框",
                f"打开诊断包保存对话框时发生错误：\n{exc}",
            )
            return None

        if not selected:
            self._append_log("[信息] 已取消导出诊断包")
            return None

        target = Path(selected)
        if target.suffix.lower() != ".zip":
            target = target.with_suffix(".zip")

        try:
            config = self.get_config()
        except Exception:
            config = None
            logger.warning("读取当前界面配置失败，诊断包将不包含当前配置", exc_info=True)

        try:
            self._append_log(f"正在生成诊断包：{target.name}")
            result = build_diagnostic_bundle(
                target,
                current_config=config,
            )
        except Exception as exc:
            logger.exception("生成诊断包失败")
            QMessageBox.warning(
                self,
                "导出诊断包失败",
                f"生成诊断包时发生错误：\n{exc}\n\n"
                f"也可以手动复制日志文件：\n{APP_LOG_FILE or '未生成'}",
            )
            self._append_log(f"[错误] 生成诊断包失败：{exc}", level=logging.ERROR)
            return None

        logger.info("诊断包已导出：%s", result)
        self._append_log(f"诊断包已导出：{result}")
        QMessageBox.information(
            self,
            "诊断包已导出",
            "诊断包已保存：\n"
            f"{result}\n\n"
            "压缩包包含最新运行日志、当前配置和系统环境信息，"
            "可以直接发送给技术支持排查。",
        )
        return result

    # ------------------------------------------------------------------
    # 结果操作
    # ------------------------------------------------------------------
    def open_output_file(self) -> None:
        if self.last_output is not None and self.last_output.exists():
            QDesktopServices.openUrl(QUrl.fromLocalFile(str(self.last_output)))
            return
        QMessageBox.warning(self, "文件不存在", "导出文件不存在或已被移动。")

    def open_output_folder(self) -> None:
        if self.last_output is not None:
            folder = self.last_output.parent
            if folder.exists():
                QDesktopServices.openUrl(QUrl.fromLocalFile(str(folder)))
                return
        QMessageBox.warning(self, "文件夹不存在", "导出文件夹不存在或已被移动。")

    def _show_error_details(self) -> None:
        dialog = QDialog(self)
        dialog.setWindowTitle("技术详情")
        dialog.resize(680, 420)
        layout = QVBoxLayout(dialog)
        layout.setContentsMargins(14, 14, 14, 12)
        layout.setSpacing(8)

        info = QLabel("以下信息可复制给技术人员排查。请勿包含敏感数据。")
        info.setWordWrap(True)
        layout.addWidget(info)

        viewer = QPlainTextEdit()
        viewer.setReadOnly(True)
        viewer.setPlainText(self._last_error_detail or self.error_message.text())
        layout.addWidget(viewer, 1)

        close_button = QPushButton("关闭")
        close_button.setObjectName("Ghost")
        close_button.clicked.connect(dialog.accept)
        layout.addWidget(close_button, 0, Qt.AlignRight)
        dialog.exec_()

    # ------------------------------------------------------------------
    # 状态与窗口
    # ------------------------------------------------------------------
    def _reset_result_area(self) -> None:
        self.result_card.setVisible(False)
        self.batch_result_card.setVisible(False)
        self.error_card.setVisible(False)
        self.warning_box.setVisible(False)
        self.progress_bar.setValue(0)
        self.progress_percent.setText("0%")
        self.progress_status.setText("等待开始…")
        self.stop_button.setText("停止处理")
        self.stop_button.setEnabled(False)
        self.batch_result_list.clear()
        for label in self.stat_values.values():
            label.setText("—")

    def _reset_state(self, clear_file: bool = False) -> None:
        if clear_file:
            self._clear_file_selection()
        self._reset_result_area()
        self.file_error.setVisible(False)
        self.file_warning.setVisible(False)
        self._set_controls_enabled(True)
        self.export_button.setEnabled(False)
        self.clear_log()
        self._append_log("就绪。请选择要清洗的 .xlsx 文件。")

    def _center_on_screen(self) -> None:
        screen = QApplication.primaryScreen()
        if screen is None:
            self.resize(980, 800)
            return
        available = screen.availableGeometry()
        width = min(1000, max(820, available.width() - 100))
        height = min(940, max(680, available.height() - 80))
        self.resize(width, height)
        frame = self.frameGeometry()
        frame.moveCenter(available.center())
        self.move(frame.topLeft())

    # ------------------------------------------------------------------
    # 自动更新
    # ------------------------------------------------------------------
    def start_update_check(self) -> None:
        """启动时在后台检查一次新版本；失败只写日志，不打扰用户。"""
        if self._update_checking or self._update_downloading:
            return
        self._update_checking = True
        signals = self._update_signals
        version = APP_VERSION

        def run() -> None:
            try:
                info = fetch_update_info(version)
            except Exception as exc:
                try:
                    signals.checkFailed.emit(str(exc))
                except RuntimeError:
                    pass
                return
            try:
                signals.checkSucceeded.emit(info)
            except RuntimeError:
                pass

        thread = threading.Thread(target=run, name="update-check", daemon=True)
        self._update_thread = thread
        thread.start()

    @pyqtSlot(object)
    def _on_update_checked(self, info) -> None:
        self._update_checking = False
        if info is None:
            logger.info("检查更新：当前已是最新版本 v%s", APP_VERSION)
            return
        if not isinstance(info, UpdateInfo):
            return
        self._update_info = info
        self.update_button.setText("下载新版本")
        tooltip = f"发现新版本 v{info.version}\n点击下载安装包"
        if info.notes:
            tooltip += f"\n\n{info.notes[:300]}"
        self.update_button.setToolTip(tooltip)
        self.update_button.setVisible(True)
        self.update_button.setEnabled(not self._processing and not self._update_downloading)
        logger.info("检查更新：发现新版本 v%s", info.version)

    @pyqtSlot(str)
    def _on_update_check_failed(self, message: str) -> None:
        self._update_checking = False
        logger.info("检查更新失败：%s", message)

    def _on_update_clicked(self) -> None:
        if self._processing or self._update_downloading:
            return
        info = self._update_info
        if info is None:
            return
        self._update_downloading = True
        self._update_cancel = threading.Event()
        cancel_event = self._update_cancel
        self.update_button.setEnabled(False)
        self.update_button.setText("正在下载… 0%")
        signals = self._update_signals

        def run() -> None:
            def report_progress(value: int) -> None:
                try:
                    signals.downloadProgress.emit(int(value))
                except RuntimeError:
                    pass

            try:
                path = download_update(
                    info,
                    update_cache_dir(),
                    progress=report_progress,
                    cancel_event=cancel_event,
                )
            except UpdateCancelled:
                try:
                    signals.downloadCancelled.emit()
                except RuntimeError:
                    pass
                return
            except Exception as exc:
                try:
                    signals.downloadFailed.emit(str(exc))
                except RuntimeError:
                    pass
                return
            try:
                signals.downloadSucceeded.emit(str(path))
            except RuntimeError:
                pass

        thread = threading.Thread(target=run, name="update-download", daemon=True)
        self._update_download_thread = thread
        thread.start()

    @pyqtSlot(int)
    def _on_update_progress(self, value: int) -> None:
        if not self._update_downloading:
            return
        self.update_button.setText(f"正在下载… {max(0, min(100, int(value)))}%")

    @pyqtSlot(str)
    def _on_update_download_succeeded(self, path_text: str) -> None:
        self._update_downloading = False
        self._update_cancel = None
        self.update_button.setText("下载新版本")
        self.update_button.setEnabled(not self._processing)
        installer_path = Path(path_text)
        logger.info("更新包下载并校验完成：%s", installer_path)
        self._append_log(f"更新包已下载并校验完成：{installer_path}")

        if not can_self_update(APP_BASE_DIR):
            QMessageBox.information(
                self,
                "更新已下载",
                "新版本安装包已下载并校验完成。\n\n"
                "当前为便携版或源码运行，程序不会自动替换。"
                f"请手动运行安装包完成更新：\n{installer_path}",
            )
            return

        try:
            process = launch_update_helper(
                installer_path,
                Path(sys.executable).resolve().parent,
                Path(sys.executable).resolve(),
            )
        except Exception as exc:
            logger.exception("启动更新助手失败")
            QMessageBox.warning(
                self,
                "无法自动更新",
                f"更新包已下载，但启动更新助手失败：\n{exc}\n\n"
                f"请手动运行安装包：\n{installer_path}",
            )
            return
        self._update_helper_process = process
        self._append_log("更新助手已启动，程序即将退出并自动安装新版本…")
        logger.info("更新助手已启动，准备退出当前程序")
        QTimer.singleShot(600, self._finish_update_install)

    def _finish_update_install(self) -> None:
        process = self._update_helper_process
        if process is None:
            return
        if process.poll() is not None:
            self._update_helper_process = None
            self.update_button.setText("下载新版本")
            self.update_button.setEnabled(not self._processing)
            self._append_log("[错误] 更新助手启动失败")
            QMessageBox.warning(
                self,
                "无法自动更新",
                "更新助手启动失败，程序未退出。\n\n"
                "请稍后重试，或前往发布页手动下载安装包：\n"
                f"{UPDATE_RELEASE_PAGE}",
            )
            return
        self._closing_for_update = True
        self.close()

    @pyqtSlot(str)
    def _on_update_download_failed(self, message: str) -> None:
        self._update_downloading = False
        self._update_cancel = None
        self.update_button.setText("下载新版本")
        self.update_button.setEnabled(not self._processing)
        logger.info("下载更新失败：%s", message)
        self._append_log(f"[错误] 下载更新失败：{message}")
        QMessageBox.warning(
            self,
            "更新下载失败",
            f"下载新版本失败：\n{message}\n\n"
            "请稍后重试，或前往发布页手动下载：\n"
            f"{UPDATE_RELEASE_PAGE}",
        )

    @pyqtSlot()
    def _on_update_download_cancelled(self) -> None:
        self._update_downloading = False
        self._update_cancel = None
        self.update_button.setText("下载新版本")
        self.update_button.setEnabled(not self._processing)

    def show_update_failure(self, code: int) -> None:
        QMessageBox.warning(
            self,
            "自动更新失败",
            f"更新助手未能完成安装（代码 {code}）。\n\n"
            "当前版本仍可继续使用。可前往发布页手动下载安装包：\n"
            f"{UPDATE_RELEASE_PAGE}",
        )

    def closeEvent(self, event) -> None:  # noqa: N802
        if self._processing:
            if self._stop_requested:
                message = "任务正在停止中，请稍等片刻再关闭窗口。"
            else:
                message = "清洗任务正在进行，请点击“停止处理”中止任务后再关闭窗口。"
            QMessageBox.information(self, "正在处理", message)
            event.ignore()
            return
        if self._update_cancel is not None:
            self._update_cancel.set()
        try:
            self.save_settings(silent=True)
        except Exception:
            logger.exception("关闭窗口时自动保存参数失败")
        event.accept()

def main() -> int:
    _boot_trace("main_entered")
    setup_logging()
    install_exception_hooks()
    _boot_trace("logging_and_hooks_ready", f"log={APP_LOG_FILE or '未生成'}")
    logger.info("进入图形界面启动流程")
    if hasattr(Qt, "AA_EnableHighDpiScaling"):
        QApplication.setAttribute(Qt.AA_EnableHighDpiScaling, True)
    if hasattr(Qt, "AA_UseHighDpiPixmaps"):
        QApplication.setAttribute(Qt.AA_UseHighDpiPixmaps, True)

    _boot_trace("before_qapplication")
    app = QApplication(sys.argv)
    _boot_trace("qapplication_created")
    app.setApplicationName(APP_NAME)
    app.setApplicationVersion(APP_VERSION)
    app.setWindowIcon(_build_app_icon())
    _boot_trace("before_mainwindow")
    window = MainWindow()
    _boot_trace("mainwindow_created")
    window.show()
    _boot_trace("mainwindow_shown")
    logger.info("主窗口已显示")
    failure_code = parse_update_failure_code(sys.argv)
    if failure_code not in (None, 0):
        QTimer.singleShot(
            0, lambda code=failure_code: window.show_update_failure(code)
        )
    window.start_update_check()
    exit_code = app.exec_()
    _boot_trace("event_loop_exited", f"code={exit_code}")
    return exit_code


if __name__ == "__main__":
    raise SystemExit(main())
