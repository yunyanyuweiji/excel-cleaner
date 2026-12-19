#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""检查 Excel核价助手 的发布版本号是否一致。

唯一版本来源：excel_cleaner_app.py 中的 APP_VERSION。
校验文件：installer/version_info.txt、installer/Excel核价助手.nsi。

用法：
    python tools/check_version.py          # 校验，不一致时退出码 1
    python tools/check_version.py --print  # 只输出版本号（供构建脚本读取）
"""
from __future__ import annotations

import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
APP_FILE = "excel_cleaner_app.py"
VERSION_INFO = "installer/version_info.txt"
NSIS_SCRIPT = "installer/Excel核价助手.nsi"
SEMVER_RE = re.compile(r"^(\d+)\.(\d+)\.(\d+)$")


def _read(rel: str) -> str:
    return (ROOT / rel).read_text(encoding="utf-8-sig")


def get_app_version() -> str:
    match = re.search(
        r'^APP_VERSION\s*=\s*["\']([^"\']+)["\']',
        _read(APP_FILE),
        re.MULTILINE,
    )
    if not match:
        raise ValueError(f"无法从 {APP_FILE} 解析 APP_VERSION")
    return match.group(1)


def check() -> tuple[str, list[str]]:
    try:
        version = get_app_version()
    except (OSError, ValueError) as exc:
        return "", [str(exc)]

    match = SEMVER_RE.match(version)
    if not match:
        return version, [f"{APP_FILE}: APP_VERSION={version!r} 不是 X.Y.Z 形式"]

    full = f"{version}.0"
    expected_tuple = tuple(int(part) for part in match.groups()) + (0,)
    problems: list[str] = []

    try:
        info_text = _read(VERSION_INFO)
    except OSError as exc:
        info_text = ""
        problems.append(f"无法读取 {VERSION_INFO}: {exc}")
    if info_text:
        for key in ("filevers", "prodvers"):
            found = re.search(
                rf"{key}=\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*\)",
                info_text,
            )
            if not found:
                problems.append(f"{VERSION_INFO}: 无法解析 {key}")
                continue
            actual = tuple(int(part) for part in found.groups())
            if actual != expected_tuple:
                problems.append(f"{VERSION_INFO}: {key}={actual} 应为 {expected_tuple}")
        for key in ("FileVersion", "ProductVersion"):
            found = re.search(rf"StringStruct\('{key}',\s*'([^']+)'\)", info_text)
            if not found:
                problems.append(f"{VERSION_INFO}: 无法解析 {key}")
            elif found.group(1) != full:
                problems.append(
                    f"{VERSION_INFO}: {key}='{found.group(1)}' 应为 '{full}'"
                )

    try:
        nsis_text = _read(NSIS_SCRIPT)
    except OSError as exc:
        nsis_text = ""
        problems.append(f"无法读取 {NSIS_SCRIPT}: {exc}")
    if nsis_text:
        checks = (
            (r'!define\s+APP_VERSION\s+"([^"]+)"', version, "APP_VERSION"),
            (r'VIProductVersion\s+"([^"]+)"', full, "VIProductVersion"),
            (r'"FileVersion"\s+"([^"]+)"', full, "FileVersion"),
        )
        for pattern, expected, name in checks:
            found = re.search(pattern, nsis_text)
            if not found:
                problems.append(f"{NSIS_SCRIPT}: 无法解析 {name}")
            elif found.group(1) != expected:
                problems.append(
                    f"{NSIS_SCRIPT}: {name}='{found.group(1)}' 应为 '{expected}'"
                )
        found = re.search(r'!define\s+OUT_FILE\s+"([^"]+)"', nsis_text)
        if not found:
            problems.append(f"{NSIS_SCRIPT}: 无法解析 OUT_FILE")
        elif f"v{version}.exe" not in found.group(1):
            problems.append(
                f"{NSIS_SCRIPT}: OUT_FILE='{found.group(1)}' 应包含 'v{version}.exe'"
            )

    return version, problems


def main(argv: list[str]) -> int:
    if "--print" in argv:
        try:
            print(get_app_version())
        except (OSError, ValueError) as exc:
            print(str(exc), file=sys.stderr)
            return 2
        return 0

    version, problems = check()
    if problems:
        print(f"版本号校验失败（APP_VERSION={version or '?'}）：")
        for problem in problems:
            print(f"  - {problem}")
        print(
            "请先统一版本号；唯一版本来源为 excel_cleaner_app.py 的 APP_VERSION。"
        )
        return 1
    print(f"版本号校验通过：{version}")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
