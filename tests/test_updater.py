# -*- coding: utf-8 -*-
"""自动更新纯逻辑测试（不联网、不启动安装包）。"""

from __future__ import annotations

import hashlib
import json
import os
import tempfile
import threading
import unittest
from pathlib import Path
from unittest.mock import patch

import excel_updater as updater


INSTALLER_BYTES = b"MZ" + b"fake-installer-content" * 16
INSTALLER_NAME = "ExcelCleaner-v2.6.0-Setup.exe"
INSTALLER_URL = (
    "https://github.com/yunyanyuweiji/excel-cleaner/releases/download/"
    f"v2.6.0/{INSTALLER_NAME}"
)


def make_payload(content: bytes = INSTALLER_BYTES, **overrides):
    payload = {
        "schema": 1,
        "version": "2.6.0",
        "published_at": "2026-12-19T00:00:00Z",
        "notes": "修复若干问题",
        "installer": {
            "name": INSTALLER_NAME,
            "url": INSTALLER_URL,
            "sha256": hashlib.sha256(content).hexdigest(),
            "size": len(content),
        },
    }
    payload.update(overrides)
    return payload


class FakeResponse:
    def __init__(self, data: bytes):
        self._data = data
        self._offset = 0

    def read(self, size: int = -1) -> bytes:
        if size is None or size < 0:
            chunk = self._data[self._offset :]
            self._offset = len(self._data)
            return chunk
        chunk = self._data[self._offset : self._offset + size]
        self._offset += len(chunk)
        return chunk

    def __enter__(self):
        return self

    def __exit__(self, exc_type, exc, tb):
        return False


class UpdaterTest(unittest.TestCase):
    def test_version_compare_and_normalize(self) -> None:
        self.assertTrue(updater.is_newer_version("2.6.0", "2.5.1"))
        self.assertTrue(updater.is_newer_version("v2.6.0", "2.5.1"))
        self.assertTrue(updater.is_newer_version("2.5.10", "2.5.9"))
        self.assertFalse(updater.is_newer_version("2.5.1", "2.5.1"))
        self.assertFalse(updater.is_newer_version("2.5.0", "2.5.1"))
        self.assertEqual(updater.normalize_version("v2.6"), "2.6.0")
        with self.assertRaises(ValueError):
            updater.is_newer_version("not-a-version", "2.5.1")

    def test_build_update_info_accepts_valid_manifest(self) -> None:
        info = updater.build_update_info(make_payload(), "2.5.1")
        self.assertIsNotNone(info)
        assert info is not None
        self.assertEqual(info.version, "2.6.0")
        self.assertEqual(info.installer_name, INSTALLER_NAME)
        self.assertEqual(info.installer_url, INSTALLER_URL)
        self.assertEqual(info.sha256, hashlib.sha256(INSTALLER_BYTES).hexdigest())
        self.assertEqual(info.size, len(INSTALLER_BYTES))
        self.assertEqual(info.notes, "修复若干问题")
        self.assertTrue(info.is_newer_than("2.5.1"))

    def test_build_update_info_returns_none_when_not_newer(self) -> None:
        self.assertIsNone(updater.build_update_info(make_payload(), "2.6.0"))
        self.assertIsNone(updater.build_update_info(make_payload(), "2.7.0"))

    def test_build_update_info_rejects_bad_manifest(self) -> None:
        bad_cases = [
            make_payload(schema=2),
            make_payload(schema=True),
            make_payload(version="bad version"),
            make_payload(installer=None),
            make_payload(installer={"name": "../evil.exe"}),
            make_payload(installer={"name": "sub/evil.exe"}),
            make_payload(installer={"name": "evil.txt"}),
            make_payload(
                installer={
                    "name": INSTALLER_NAME,
                    "url": INSTALLER_URL.replace("https://", "http://"),
                    "sha256": "0" * 64,
                    "size": 10,
                }
            ),
            make_payload(
                installer={
                    "name": INSTALLER_NAME,
                    "url": INSTALLER_URL.replace(
                        "yunyanyuweiji/excel-cleaner", "someone/other-repo"
                    ),
                    "sha256": "0" * 64,
                    "size": 10,
                }
            ),
            make_payload(
                installer={
                    "name": INSTALLER_NAME,
                    "url": INSTALLER_URL.replace("github.com", "evil.example.com"),
                    "sha256": "0" * 64,
                    "size": 10,
                }
            ),
            make_payload(
                installer={
                    "name": INSTALLER_NAME,
                    "url": INSTALLER_URL,
                    "sha256": "xyz",
                    "size": 10,
                }
            ),
            make_payload(
                installer={
                    "name": INSTALLER_NAME,
                    "url": INSTALLER_URL,
                    "sha256": "0" * 64,
                    "size": 0,
                }
            ),
            make_payload(
                installer={
                    "name": INSTALLER_NAME,
                    "url": INSTALLER_URL,
                    "sha256": "0" * 64,
                    "size": "10",
                }
            ),
            make_payload(notes="x" * 4001),
            ["not", "an", "object"],
        ]
        for payload in bad_cases:
            with self.subTest(payload=payload):
                with self.assertRaises(updater.UpdateError):
                    updater.build_update_info(payload, "2.5.1")

    def test_fetch_update_info_parses_manifest(self) -> None:
        raw = json.dumps(make_payload()).encode("utf-8")
        with patch.object(updater, "_read_url", return_value=raw):
            info = updater.fetch_update_info("2.5.1")
        self.assertIsNotNone(info)
        assert info is not None
        self.assertEqual(info.version, "2.6.0")

        with patch.object(updater, "_read_url", return_value=b"not-json"):
            with self.assertRaises(updater.UpdateError):
                updater.fetch_update_info("2.5.1")

    def test_download_verifies_and_reuses_cached_file(self) -> None:
        info = updater.build_update_info(make_payload(), "2.5.1")
        assert info is not None
        with tempfile.TemporaryDirectory() as temp:
            progress: list[int] = []
            with patch.object(
                updater,
                "_open_url",
                lambda url, timeout: FakeResponse(INSTALLER_BYTES),
            ):
                target = updater.download_update(
                    info, Path(temp), progress=progress.append
                )
            self.assertEqual(target.name, INSTALLER_NAME)
            self.assertEqual(target.read_bytes(), INSTALLER_BYTES)
            self.assertEqual(progress[0], 0)
            self.assertEqual(progress[-1], 100)
            self.assertEqual(list(Path(temp).glob("*.part")), [])

            progress.clear()
            with patch.object(
                updater, "_open_url", side_effect=AssertionError("不应重新联网")
            ):
                again = updater.download_update(
                    info, Path(temp), progress=progress.append
                )
            self.assertEqual(again, target)
            self.assertEqual(progress, [100])

    def test_download_rejects_bad_hash_and_size(self) -> None:
        good = updater.build_update_info(make_payload(), "2.5.1")
        assert good is not None
        bad_hash_payload = make_payload()
        bad_hash_payload["installer"]["sha256"] = "0" * 64
        bad_hash = updater.build_update_info(bad_hash_payload, "2.5.1")
        assert bad_hash is not None
        bad_size_payload = make_payload()
        bad_size_payload["installer"]["size"] = len(INSTALLER_BYTES) + 1
        bad_size = updater.build_update_info(bad_size_payload, "2.5.1")
        assert bad_size is not None

        with tempfile.TemporaryDirectory() as temp:
            with patch.object(
                updater,
                "_open_url",
                lambda url, timeout: FakeResponse(INSTALLER_BYTES),
            ):
                with self.assertRaises(updater.UpdateError):
                    updater.download_update(bad_hash, Path(temp))
                with self.assertRaises(updater.UpdateError):
                    updater.download_update(bad_size, Path(temp))
            self.assertEqual(list(Path(temp).iterdir()), [])

    def test_download_rejects_oversized_stream_and_cancel(self) -> None:
        small_payload = make_payload(content=b"abcd")
        info = updater.build_update_info(small_payload, "2.5.1")
        assert info is not None
        with tempfile.TemporaryDirectory() as temp:
            with patch.object(
                updater,
                "_open_url",
                lambda url, timeout: FakeResponse(b"abcdefghij"),
            ):
                with self.assertRaises(updater.UpdateError):
                    updater.download_update(info, Path(temp))
            self.assertEqual(list(Path(temp).iterdir()), [])

            event = threading.Event()
            event.set()
            with self.assertRaises(updater.UpdateCancelled):
                updater.download_update(info, Path(temp), cancel_event=event)
            self.assertEqual(list(Path(temp).iterdir()), [])

    def test_can_self_update_and_failure_arg(self) -> None:
        with tempfile.TemporaryDirectory() as temp:
            base = Path(temp)
            self.assertTrue(updater.can_self_update(base, frozen=True))
            self.assertFalse(updater.can_self_update(base, frozen=False))
            (base / updater.PORTABLE_MARKER_NAME).write_text("portable", encoding="utf-8")
            self.assertFalse(updater.can_self_update(base, frozen=True))

        self.assertEqual(
            updater.parse_update_failure_code([APP_NAME := "app.exe"]), None
        )
        self.assertEqual(
            updater.parse_update_failure_code(["app.exe", "--update-failed=2"]), 2
        )
        self.assertEqual(
            updater.parse_update_failure_code(["--update-failed=bad"]), 1
        )

    def test_helper_script_and_command_use_powershell_silent_install(self) -> None:
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            script = updater.write_update_helper_script(root / "apply.ps1")
            text = script.read_text(encoding="ascii")
            self.assertIn("Start-Process", text)
            self.assertIn("'/S'", text)
            self.assertIn("/D=", text)
            self.assertIn("--update-failed=$exitCode", text)
            self.assertIn("$restartAllowed", text)
            with patch.dict(os.environ, {"LOCALAPPDATA": str(root)}):
                self.assertEqual(
                    updater.update_helper_dir(),
                    root / "ExcelCleanerApp" / "updater-helper",
                )
            command = updater.build_helper_command(
                script,
                root / "setup.exe",
                root / "installed",
                root / "installed" / "app.exe",
                root / "result.txt",
                parent_pid=4321,
            )
            self.assertEqual(command[0], "powershell.exe")
            self.assertIn("-ExecutionPolicy", command)
            self.assertIn("Bypass", command)
            self.assertIn("4321", command)
            self.assertIn("-WindowStyle", command)
            self.assertIn("Hidden", command)


if __name__ == "__main__":
    unittest.main()
