# -*- coding: utf-8 -*-
"""PyQt5 界面冒烟测试。运行：python -m unittest discover -s tests -v"""

from __future__ import annotations

import os
import sys
import tempfile
import threading
import time
import unittest
import zipfile
from pathlib import Path
from unittest import mock

os.environ.setdefault("QT_QPA_PLATFORM", "windows")

PROJECT_DIR = Path(__file__).resolve().parents[1]
if str(PROJECT_DIR) not in sys.path:
    sys.path.insert(0, str(PROJECT_DIR))

from openpyxl import load_workbook  # noqa: E402
from PyQt5.QtTest import QSignalSpy, QTest  # noqa: E402
from PyQt5.QtWidgets import QApplication, QFileDialog, QMessageBox  # noqa: E402

from excel_cleaner_app import (  # noqa: E402
    APP_VERSION,
    BOOT_TRACE_PATH,
    MainWindow,
    flush_logging_handlers,
    handle_uncaught_exception,
    latest_log_file,
)
from excel_cleaner_core import CleanerConfig, CleanerError, ProcessInterruptedError  # noqa: E402
from excel_updater import UpdateInfo  # noqa: E402

try:
    from tests.workbook_factory import build_activity_workbook, build_template_workbook
except ModuleNotFoundError:  # 直接运行 tests/test_ui.py 时
    from workbook_factory import build_activity_workbook, build_template_workbook  # type: ignore


class CleanerUiTest(unittest.TestCase):
    app: QApplication

    @classmethod
    def setUpClass(cls) -> None:
        cls.app = QApplication.instance() or QApplication([])

    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory(prefix="excel-cleaner-ui-")
        self.root = Path(self.temp.name)
        self.input = self.root / "input.xlsx"
        self.output = self.root / "output.xlsx"
        build_template_workbook(
            self.input,
            [
                {"sku": "SKU-1", "i": "3.73", "j": "3.05"},
                {"sku": "SKU-2", "i": "11.00", "j": "3.10"},
                {"sku": "SKU-3", "i": 12, "j": 3.2},
            ],
        )
        self.window = MainWindow(settings_path=self.root / "config.json")

    def tearDown(self) -> None:
        deadline = time.monotonic() + 10
        while self.window._processing and time.monotonic() < deadline:
            self.app.processEvents()
            time.sleep(0.01)
        self.window.close()
        self.window.deleteLater()
        self.app.processEvents()
        self.temp.cleanup()

    def test_load_file_sets_target_and_default_output(self) -> None:
        self.assertTrue(self.window.load_file(self.input))
        self.assertEqual(self.window.selected_file, self.input.resolve())
        self.assertTrue(self.window.export_button.isEnabled())
        self.assertTrue(self.window.file_info.isVisibleTo(self.window))
        output_text = self.window.output_edit.text()
        self.assertTrue(output_text.endswith(".xlsx"))
        self.assertNotEqual(Path(output_text).resolve(), self.input.resolve())

    def test_invalid_extension_is_rejected(self) -> None:
        bad = self.root / "bad.txt"
        bad.write_text("not excel", encoding="utf-8")
        self.assertFalse(self.window.load_file(bad))
        self.assertIsNone(self.window.selected_file)
        self.assertFalse(self.window.export_button.isEnabled())
        self.assertTrue(self.window.file_error.isVisibleTo(self.window))

    def test_export_in_worker_thread(self) -> None:
        self.assertTrue(self.window.load_file(self.input))
        spy = QSignalSpy(self.window.exportFinished)
        self.assertTrue(self.window.start_export(self.output))

        self.assertTrue(spy.wait(30000), "导出任务 30 秒内未完成")
        self.assertEqual(len(spy), 1)
        self.assertTrue(spy[0][0])
        self.assertTrue(self.output.exists())
        self.assertIsNotNone(self.window.last_output)

        # 等待线程清理完成，避免窗口销毁时线程仍在运行。
        QTest.qWait(100)
        deadline = time.monotonic() + 5
        while self.window._thread is not None and time.monotonic() < deadline:
            self.app.processEvents()
            time.sleep(0.01)

        workbook = load_workbook(self.output)
        try:
            self.assertEqual(workbook.sheetnames[2], "Template")
            sheet = workbook["Template"]
            self.assertEqual(sheet["L3"].value, "Accept")
            self.assertEqual(sheet["L4"].value, "Accept")
            self.assertEqual(sheet.max_row, 4)
        finally:
            workbook.close()

    def test_failure_state_is_visible(self) -> None:
        self.window._on_failure("测试错误", "traceback line")
        self.assertTrue(self.window.error_card.isVisibleTo(self.window))
        self.assertIn("测试错误", self.window.error_message.text())

    def test_advanced_settings_round_trip(self) -> None:
        self.window.supply_spin.setValue(12.0)
        self.window.activity_spin.setValue(4.5)
        self.window.low_spin.setValue(2.25)
        config = self.window.get_config()
        self.assertAlmostEqual(config.supply_price, 12.0)
        self.assertAlmostEqual(config.activity_price, 4.5)
        self.assertAlmostEqual(config.low_price, 2.25)

        self.window.reset_config()
        default = self.window.get_config()
        self.assertAlmostEqual(default.supply_price, 11.0)
        self.assertAlmostEqual(default.activity_price, 3.2)
        self.assertAlmostEqual(default.low_price, 3.0)

    def test_loading_file_does_not_change_settings(self) -> None:
        """导入新文件不得重置或改动任何清洗参数。"""
        self.window.supply_spin.setValue(12.5)
        self.window.activity_spin.setValue(4.25)
        self.window.low_spin.setValue(2.75)
        before = self.window.get_config()

        self.assertTrue(self.window.load_file(self.input))
        after = self.window.get_config()

        self.assertEqual(after, before)
        self.assertIn("参数快照（导入后）", self.window.log_view.toPlainText())
        self.assertIn("表头第 1 行", self.window.file_meta_label.text())

    def test_wheel_does_not_change_threshold(self) -> None:
        """鼠标滚轮滚动页面时，不得误改阈值。"""
        spin = self.window.supply_spin
        spin.setValue(12.0)

        class _Wheel:
            ignored = False

            def ignore(self) -> None:
                self.ignored = True

        event = _Wheel()
        spin.wheelEvent(event)  # type: ignore[arg-type]
        self.assertTrue(event.ignored)
        self.assertAlmostEqual(spin.value(), 12.0)

    def test_header_validation_rejects_missing_header(self) -> None:
        """表头缺失时导入失败，并指出缺失的表头。"""
        bad = self.root / "bad_headers.xlsx"
        build_template_workbook(bad, [{"sku": "SKU-1", "i": 11, "j": 3.1}])
        workbook = load_workbook(bad)
        workbook["Template"]["J1"] = "Wrong Header"
        workbook.save(bad)
        workbook.close()

        self.assertFalse(self.window.load_file(bad))
        self.assertTrue(self.window.file_error.isVisibleTo(self.window))
        self.assertFalse(self.window.export_button.isEnabled())
        message = self.window.file_error.text()
        self.assertIn("表头校验失败", message)
        self.assertIn("Recommended base price", message)

    def test_export_uses_custom_three_params(self) -> None:
        custom = self.root / "custom.xlsx"
        build_template_workbook(
            custom,
            [
                {"sku": "SKU-A", "i": 9.0, "j": 3.1},
                {"sku": "SKU-B", "i": 11.0, "j": 3.5},
            ],
        )

        self.assertTrue(self.window.load_file(custom))
        config = CleanerConfig(supply_price=9.0, activity_price=3.2, low_price=3.0)
        spy = QSignalSpy(self.window.exportFinished)
        self.assertTrue(self.window.start_export(self.output, config))
        self.assertTrue(spy.wait(30000), "自定义参数导出超时")
        self.assertEqual(len(spy), 1)
        self.assertTrue(spy[0][0])

        result_book = load_workbook(self.output)
        try:
            out = result_book["Template"]
            self.assertEqual(out["E3"].value, "SKU-B")
            self.assertEqual(out["L3"].value, "Accept")
            self.assertEqual(out.max_row, 3)
        finally:
            result_book.close()
        self.assertIn("完成：", self.window.log_view.toPlainText())

    def test_stop_control_interrupts_without_output(self) -> None:
        def slow_process(input_path, output_path, progress=None, config=None, stop_event=None):
            if progress:
                progress(10, "模拟处理中…")
            stop_event.wait(10)
            raise ProcessInterruptedError("用户中止")

        self.assertTrue(self.window.load_file(self.input))
        with mock.patch("excel_cleaner_app.process_workbook", side_effect=slow_process), \
                mock.patch.object(QMessageBox, "question", return_value=QMessageBox.Yes), \
                mock.patch.object(QMessageBox, "information", return_value=QMessageBox.Ok):
            spy = QSignalSpy(self.window.exportFinished)
            self.assertTrue(self.window.start_export(self.output))
            self.assertTrue(self.window.stop_button.isEnabled())
            self.window._on_stop_clicked()
            self.assertFalse(self.window.stop_button.isEnabled())
            self.assertTrue(spy.wait(10000), "停止任务未在 10 秒内结束")

        self.assertEqual(len(spy), 1)
        self.assertFalse(spy[0][0])
        self.assertFalse(self.output.exists())
        self.assertIn("用户手动中止了任务", self.window.log_view.toPlainText())

        deadline = time.monotonic() + 5
        while self.window._thread is not None and time.monotonic() < deadline:
            self.app.processEvents()
            time.sleep(0.01)
        self.assertFalse(self.window.stop_button.isEnabled())
        self.assertTrue(self.window.export_button.isEnabled())

    def test_permission_precheck_is_friendly(self) -> None:
        self.assertTrue(self.window.load_file(self.input))
        with mock.patch(
            "excel_cleaner_app.ensure_output_writable",
            side_effect=CleanerError("目标文件夹没有写入权限，请更换导出位置（建议保存到桌面或 D 盘）"),
        ), mock.patch.object(QMessageBox, "warning", return_value=QMessageBox.Ok) as warning:
            self.assertFalse(self.window.start_export(self.output))
        self.assertTrue(warning.called)
        self.assertIn("没有写入权限", self.window.file_error.text())
        self.assertFalse(self.output.exists())


    def test_choose_output_directory_updates_field(self) -> None:
        self.assertTrue(self.window.load_file(self.input))
        chosen = self.root / "chosen"
        chosen.mkdir()
        with mock.patch.object(QFileDialog, "getExistingDirectory", return_value=str(chosen)):
            self.window.choose_output_path()
        output = Path(self.window.output_edit.text())
        self.assertEqual(output.parent, chosen.resolve())
        self.assertTrue(output.name.endswith(".xlsx"))
        self.assertIn("导出位置已更新", self.window.log_view.toPlainText())

    def test_choose_output_directory_exception_is_handled(self) -> None:
        self.assertTrue(self.window.load_file(self.input))
        old_text = self.window.output_edit.text()
        with mock.patch.object(
            QFileDialog,
            "getExistingDirectory",
            side_effect=RuntimeError("模拟对话框崩溃"),
        ), mock.patch.object(QMessageBox, "warning", return_value=QMessageBox.Ok) as warning:
            self.window.choose_output_path()
        self.assertTrue(warning.called)
        self.assertEqual(self.window.output_edit.text(), old_text)

    def test_export_diagnostic_bundle_contains_environment_and_log(self) -> None:
        self.assertTrue(self.window.load_file(self.input))
        target = self.root / "diagnostics.zip"
        with mock.patch.object(
            QFileDialog,
            "getSaveFileName",
            return_value=(str(target), "ZIP 压缩包 (*.zip)"),
        ), mock.patch.object(QMessageBox, "information", return_value=QMessageBox.Ok):
            result = self.window.export_diagnostic_bundle()

        self.assertEqual(result, target)
        self.assertTrue(target.exists())
        with zipfile.ZipFile(target) as archive:
            names = archive.namelist()
            environment = archive.read("environment.txt").decode("utf-8")
        self.assertIn("environment.txt", names)
        self.assertIn("current_config.json", names)
        self.assertIn("boot.txt", names)
        self.assertTrue(any(name.startswith("logs/") and name.endswith(".log") for name in names))
        self.assertIn("Python", environment)
        self.assertIn("PyQt5", environment)

    def test_uncaught_exception_hook_logs_crash(self) -> None:
        with mock.patch.object(sys, "__excepthook__"):
            try:
                raise RuntimeError("模拟未捕获异常")
            except RuntimeError:
                handle_uncaught_exception(*sys.exc_info())
        flush_logging_handlers()
        log_file = latest_log_file()
        self.assertIsNotNone(log_file)
        text = Path(log_file).read_text(encoding="utf-8")
        self.assertIn("未捕获异常", text)
        self.assertIn("模拟未捕获异常", text)

    def test_boot_trace_records_early_stages(self) -> None:
        self.assertIsNotNone(BOOT_TRACE_PATH)
        text = Path(BOOT_TRACE_PATH).read_text(encoding="utf-8")
        for stage in (
            "module_loaded",
            "before_pyqt_import",
            "pyqt_imported",
            "core_imported",
        ):
            self.assertIn(stage, text)

    def test_run_app_bat_uses_console_python(self) -> None:
        text = (PROJECT_DIR / "run_app.bat").read_text(
            encoding="utf-8", errors="ignore"
        ).lower()
        self.assertIn("python.exe", text)
        self.assertNotIn("pythonw.exe", text)
        self.assertIn("pause", text)

    def test_branding_and_window_icon(self) -> None:
        from excel_cleaner_app import APP_NAME

        self.assertEqual(APP_NAME, "Excel核价助手")
        self.assertEqual(self.window.windowTitle(), "Excel核价助手")
        self.assertFalse(self.window.windowIcon().isNull())
        self.assertFalse(self.window.windowIcon().pixmap(64, 64).isNull())

    def test_activity_mode_switches_settings(self) -> None:
        self.window._set_mode("activity")
        self.assertEqual(self.window._mode, "activity")
        self.assertTrue(self.window.activity_settings_panel.isVisibleTo(self.window))
        self.assertFalse(self.window.nuclear_settings_panel.isVisibleTo(self.window))
        self.window._set_mode("nuclear")
        self.assertEqual(self.window._mode, "nuclear")
        self.assertTrue(self.window.nuclear_settings_panel.isVisibleTo(self.window))
        self.assertFalse(self.window.activity_settings_panel.isVisibleTo(self.window))

    def test_activity_batch_export(self) -> None:
        activity_input = build_activity_workbook(self.root / "活动样例.xlsx")
        self.window._set_mode("activity")
        self.window._add_files([str(activity_input)])
        self.assertEqual(len(self.window._batch_files), 1)

        spy = QSignalSpy(self.window.exportFinished)
        self.assertTrue(self.window.start_batch_export())
        self.assertTrue(spy.wait(30000), "活动批量导出 30 秒内未完成")
        self.assertTrue(spy[0][0])

        output = activity_input.with_name("活动样例_cleaned.xlsx")
        self.assertTrue(output.exists())
        self.assertTrue(self.window.batch_result_card.isVisibleTo(self.window))

        workbook = load_workbook(output, data_only=True)
        try:
            sheet = workbook["Template"]
            self.assertEqual(sheet.max_row, 7)
            self.assertEqual([sheet[f"C{row}"].value for row in range(3, 7)], [3.2] * 4)
            self.assertEqual([sheet[f"D{row}"].value for row in range(3, 8)], [3000] * 5)
            self.assertEqual(
                [sheet[f"F{row}"].value for row in range(3, 8)],
                ["keep", "keep", "delete", "keep", "blank keep"],
            )
            # 活动模板必须展平 D/F 合并，确保 Temu 每一行都能读到必填值。
            self.assertEqual({str(item) for item in sheet.merged_cells.ranges}, set())
        finally:
            workbook.close()

        deadline = time.monotonic() + 5
        while self.window._thread is not None and time.monotonic() < deadline:
            self.app.processEvents()
            time.sleep(0.01)

    def test_activity_name_cleanup_and_split(self) -> None:
        source = build_activity_workbook(
            self.root
            / "Downloads_Bulk_Upload_Template_741070853114375_Lightning_Deals_999.xlsx"
        )
        self.window._set_mode("activity")
        self.window._add_files([str(source)])
        self.assertEqual(len(self.window._batch_files), 1)

        spy = QSignalSpy(self.window.exportFinished)
        with mock.patch("excel_cleaner_app.ACTIVITY_MAX_ROWS", 2):
            self.assertTrue(self.window.start_batch_export())
            self.assertTrue(spy.wait(30000), "活动拆分导出 30 秒内未完成")
        self.assertTrue(spy[0][0])

        outputs = [
            self.root / f"Lightning_Deals_999_cleaned_{index}.xlsx"
            for index in range(1, 4)
        ]
        for output in outputs:
            self.assertTrue(output.exists(), output.name)
        self.assertFalse((self.root / "Lightning_Deals_999_cleaned.xlsx").exists())
        self.assertIn("已拆分为 3 个文件", self.window.batch_result_list.item(0).text())

        for output in outputs:
            workbook = load_workbook(output)
            try:
                self.assertEqual(
                    workbook.sheetnames,
                    ["Instructions", "Data Definitions", "Template"],
                )
                self.assertLessEqual(workbook["Template"].max_row - 2, 2)
            finally:
                workbook.close()

        deadline = time.monotonic() + 5
        while self.window._thread is not None and time.monotonic() < deadline:
            self.app.processEvents()
            time.sleep(0.01)

    def test_save_and_load_settings(self) -> None:
        self.window._set_mode("activity")
        self.window.supply_spin.setValue(12.5)
        self.window.activity_spin.setValue(4.2)
        self.window.low_spin.setValue(3.3)
        self.window.act_col_c_edit.setText("E")
        self.window.act_c_threshold_spin.setValue(2.5)
        self.window.act_d_value_spin.setValue(1234)
        self.window.save_settings()
        self.assertTrue((self.root / "config.json").exists())

        second = MainWindow(settings_path=self.root / "config.json")
        try:
            self.assertEqual(second._mode, "activity")
            self.assertAlmostEqual(second.supply_spin.value(), 12.5)
            self.assertAlmostEqual(second.activity_spin.value(), 4.2)
            self.assertAlmostEqual(second.low_spin.value(), 3.3)
            self.assertEqual(second.act_col_c_edit.text(), "E")
            self.assertEqual(second.act_c_threshold_spin.value(), 2.5)
            self.assertEqual(second.act_d_value_spin.value(), 1234)
        finally:
            second.close()
            second.deleteLater()
            self.app.processEvents()

    def test_old_settings_version_resets_nuclear_params(self) -> None:
        """旧版五参数配置不再沿用，核价参数重置为默认三参数。"""
        import json

        settings = self.root / "old_config.json"
        settings.write_text(
            json.dumps(
                {
                    "version": 1,
                    "mode": "nuclear",
                    "nuclear": {
                        "col_i": "B",
                        "col_j": "C",
                        "col_l": "D",
                        "accept_threshold": 4.5,
                        "j_delete_limit": 2.8,
                        "delete_low": 2.5,
                        "delete_high": 4.0,
                        "delete_i_value": 12.0,
                    },
                }
            ),
            encoding="utf-8",
        )
        old = MainWindow(settings_path=settings)
        try:
            self.assertEqual(old._mode, "nuclear")
            self.assertAlmostEqual(old.supply_spin.value(), 11.0)
            self.assertAlmostEqual(old.activity_spin.value(), 3.2)
            self.assertAlmostEqual(old.low_spin.value(), 3.0)
            self.assertFalse(hasattr(old, "col_i_edit"))
        finally:
            old.close()
            old.deleteLater()
            self.app.processEvents()

    def test_nuclear_batch_export(self) -> None:
        second = self.root / "input2.xlsx"
        build_template_workbook(
            second,
            [{"sku": "SKU-9", "i": "11.00", "j": "2.50"}],
        )
        self.window._add_files([str(self.input), str(second)])
        self.assertEqual(len(self.window._batch_files), 2)

        spy = QSignalSpy(self.window.exportFinished)
        self.assertTrue(self.window.start_batch_export())
        self.assertTrue(spy.wait(30000), "核价批量导出 30 秒内未完成")
        self.assertTrue(spy[0][0])

        self.assertTrue((self.root / "input_cleaned.xlsx").exists())
        self.assertTrue((self.root / "input2_cleaned.xlsx").exists())
        self.assertEqual(self.window.batch_result_list.count(), 2)

        deadline = time.monotonic() + 5
        while self.window._thread is not None and time.monotonic() < deadline:
            self.app.processEvents()
            time.sleep(0.01)

    def test_single_batch_file_shows_output_dir_and_exports(self) -> None:
        """批量列表只有 1 个文件时也走批量导出，不再落入隐藏的单文件分支。"""
        self.window._add_files([str(self.input)])
        self.assertEqual(len(self.window._batch_files), 1)
        self.assertIn("批量输出目录", self.window.output_label.text())
        self.assertFalse(self.window.output_edit.isHidden())
        self.assertEqual(Path(self.window.output_edit.text()), self.root.resolve())
        self.assertEqual(self.window.browse_output_button.text(), "选择导出目录")
        self.assertEqual(self.window.export_button.text(), "批量导出（1 个文件）")

        spy = QSignalSpy(self.window.exportFinished)
        self.window._on_export_clicked()
        self.assertTrue(spy.wait(30000), "单文件批量导出 30 秒内未完成")
        self.assertTrue(spy[0][0])
        self.assertFalse(self.window.file_error.isVisibleTo(self.window))
        self.assertTrue((self.root / "input_cleaned.xlsx").exists())

        deadline = time.monotonic() + 5
        while self.window._thread is not None and time.monotonic() < deadline:
            self.app.processEvents()
            time.sleep(0.01)

    def test_batch_choose_output_directory_and_export(self) -> None:
        second = self.root / "input2.xlsx"
        build_template_workbook(
            second,
            [{"sku": "SKU-9", "i": "11.00", "j": "2.50"}],
        )
        chosen = self.root / "chosen-output"
        chosen.mkdir()
        self.window._add_files([str(self.input), str(second)])
        with mock.patch.object(
            QFileDialog, "getExistingDirectory", return_value=str(chosen)
        ):
            self.window.choose_output_path()

        self.assertEqual(Path(self.window.output_edit.text()), chosen.resolve())
        self.assertIn("批量导出位置已更新", self.window.log_view.toPlainText())

        spy = QSignalSpy(self.window.exportFinished)
        self.assertTrue(self.window.start_batch_export())
        self.assertTrue(spy.wait(30000), "自定义目录批量导出 30 秒内未完成")
        self.assertTrue(spy[0][0])
        self.assertTrue((chosen / "input_cleaned.xlsx").exists())
        self.assertTrue((chosen / "input2_cleaned.xlsx").exists())
        self.assertFalse((self.root / "input_cleaned.xlsx").exists())
        self.assertIn(f"批量导出目录：{chosen.resolve()}", self.window.log_view.toPlainText())

        deadline = time.monotonic() + 5
        while self.window._thread is not None and time.monotonic() < deadline:
            self.app.processEvents()
            time.sleep(0.01)

    def test_activity_custom_output_directory_and_split(self) -> None:
        source = build_activity_workbook(
            self.root
            / "Downloads_Bulk_Upload_Template_741070853114375_Lightning_Deals_999.xlsx"
        )
        chosen = self.root / "activity-output"
        chosen.mkdir()
        self.window._set_mode("activity")
        self.window._add_files([str(source)])
        self.assertIn("批量输出目录", self.window.output_label.text())
        self.assertEqual(Path(self.window.output_edit.text()), self.root.resolve())
        with mock.patch.object(
            QFileDialog, "getExistingDirectory", return_value=str(chosen)
        ):
            self.window.choose_output_path()
        self.assertEqual(Path(self.window.output_edit.text()), chosen.resolve())

        spy = QSignalSpy(self.window.exportFinished)
        with mock.patch("excel_cleaner_app.ACTIVITY_MAX_ROWS", 2):
            self.assertTrue(self.window.start_batch_export())
            self.assertTrue(spy.wait(30000), "活动自定义目录拆分导出 30 秒内未完成")
        self.assertTrue(spy[0][0])

        outputs = [
            chosen / f"Lightning_Deals_999_cleaned_{index}.xlsx"
            for index in range(1, 4)
        ]
        for output in outputs:
            self.assertTrue(output.exists(), output.name)
        self.assertFalse((self.root / "Lightning_Deals_999_cleaned_1.xlsx").exists())
        self.assertEqual(self.window.batch_result_list.count(), 1)

        deadline = time.monotonic() + 5
        while self.window._thread is not None and time.monotonic() < deadline:
            self.app.processEvents()
            time.sleep(0.01)

    def test_batch_output_dir_rejects_file_path(self) -> None:
        self.window._add_files([str(self.input)])
        self.window.output_edit.setText(str(self.input))
        with mock.patch.object(QMessageBox, "warning", return_value=QMessageBox.Ok):
            self.assertFalse(self.window.start_batch_export())
        self.assertIn("文件夹", self.window.file_error.text())
        self.assertFalse((self.root / "input_cleaned.xlsx").exists())

    def test_activity_batch_continues_after_one_file_fails(self) -> None:
        good = build_activity_workbook(self.root / "good.xlsx")
        empty = build_activity_workbook(self.root / "empty.xlsx")
        workbook = load_workbook(empty)
        workbook["Template"].delete_rows(3, workbook["Template"].max_row)
        workbook.save(empty)
        workbook.close()

        self.window._set_mode("activity")
        self.window._add_files([str(good), str(empty)])
        self.assertEqual(len(self.window._batch_files), 2)

        spy = QSignalSpy(self.window.exportFinished)
        with mock.patch.object(
            QMessageBox, "warning", return_value=QMessageBox.Ok
        ):
            self.assertTrue(self.window.start_batch_export())
            self.assertTrue(spy.wait(30000), "活动批量导出 30 秒内未完成")
        self.assertFalse(spy[0][0])
        self.assertTrue((self.root / "good_cleaned.xlsx").exists())
        self.assertFalse((self.root / "empty_cleaned.xlsx").exists())
        self.assertEqual(self.window.batch_result_list.count(), 2)
        self.assertIn("失败", self.window.batch_result_sub.text())

        deadline = time.monotonic() + 5
        while self.window._thread is not None and time.monotonic() < deadline:
            self.app.processEvents()
            time.sleep(0.01)

    def test_activity_header_validation_popup(self) -> None:
        bad = build_activity_workbook(self.root / "错误表头.xlsx")
        workbook = load_workbook(bad)
        workbook["Template"]["C1"] = "Wrong Header"
        workbook.save(bad)
        workbook.close()

        self.window._set_mode("activity")
        with mock.patch.object(
            QMessageBox, "warning", return_value=QMessageBox.Ok
        ) as warning:
            self.window._add_files([str(bad)])

        self.assertEqual(len(self.window._batch_files), 0)
        self.assertTrue(warning.called)
        message = warning.call_args[0][2]
        self.assertIn("错误表头.xlsx", message)
        self.assertIn("C 列", message)
        self.assertIn("Activity base price-USD", message)

    def _update_info(self) -> UpdateInfo:
        return UpdateInfo(
            current_version=APP_VERSION,
            version="9.9.9",
            installer_name="ExcelCleaner-v9.9.9-Setup.exe",
            installer_url=(
                "https://github.com/yunyanyuweiji/excel-cleaner/releases/download/"
                "v9.9.9/ExcelCleaner-v9.9.9-Setup.exe"
            ),
            sha256="0" * 64,
            size=123,
            notes="测试更新说明",
        )

    def test_version_label_and_update_button_hidden_by_default(self) -> None:
        self.assertEqual(
            self.window.version_label.text(), f"当前版本 v{APP_VERSION}"
        )
        self.assertTrue(self.window.update_button.isHidden())
        self.assertEqual(self.window.update_button.text(), "下载新版本")

    def test_update_check_shows_bordered_download_button(self) -> None:
        info = self._update_info()
        with mock.patch("excel_cleaner_app.fetch_update_info", return_value=info):
            self.window.start_update_check()
            deadline = time.monotonic() + 5
            while self.window._update_checking and time.monotonic() < deadline:
                self.app.processEvents()
                time.sleep(0.01)
            self.app.processEvents()
        self.assertFalse(self.window._update_checking)
        self.assertFalse(self.window.update_button.isHidden())
        self.assertTrue(self.window.update_button.isEnabled())
        self.assertEqual(self.window.update_button.text(), "下载新版本")
        self.assertIn("9.9.9", self.window.update_button.toolTip())
        self.assertIn("测试更新说明", self.window.update_button.toolTip())

    def test_update_download_launches_silent_installer_helper(self) -> None:
        info = self._update_info()
        installer = self.root / info.installer_name
        installer.write_bytes(b"fake")
        fake_process = mock.Mock()
        fake_process.poll.return_value = None
        with mock.patch("excel_cleaner_app.fetch_update_info", return_value=info):
            self.window._on_update_checked(info)
        with (
            mock.patch(
                "excel_cleaner_app.download_update", return_value=installer
            ) as download,
            mock.patch("excel_cleaner_app.update_cache_dir", return_value=self.root),
            mock.patch("excel_cleaner_app.can_self_update", return_value=True),
            mock.patch(
                "excel_cleaner_app.launch_update_helper",
                return_value=fake_process,
            ) as launch,
            mock.patch.object(self.window, "_finish_update_install"),
            mock.patch("excel_cleaner_app.QTimer.singleShot"),
        ):
            self.window._on_update_clicked()
            deadline = time.monotonic() + 5
            while self.window._update_downloading and time.monotonic() < deadline:
                self.app.processEvents()
                time.sleep(0.01)
            self.app.processEvents()
        self.assertFalse(self.window._update_downloading)
        download.assert_called_once()
        launch.assert_called_once()
        install_dir = launch.call_args[0][1]
        restart_exe = launch.call_args[0][2]
        self.assertEqual(restart_exe.name.lower(), "python.exe")
        self.assertTrue(install_dir.exists())

    def test_update_portable_does_not_auto_replace(self) -> None:
        installer = self.root / "ExcelCleaner-v9.9.9-Setup.exe"
        installer.write_bytes(b"fake")
        with (
            mock.patch("excel_cleaner_app.can_self_update", return_value=False),
            mock.patch("excel_cleaner_app.launch_update_helper") as launch,
            mock.patch.object(
                QMessageBox, "information", return_value=QMessageBox.Ok
            ) as information,
        ):
            self.window._update_downloading = True
            self.window._on_update_download_succeeded(str(installer))
        launch.assert_not_called()
        self.assertTrue(information.called)
        self.assertIn("不会自动替换", information.call_args[0][2])

    def test_update_download_failure_resets_button(self) -> None:
        self.window._on_update_checked(self._update_info())
        self.window._update_downloading = True
        with mock.patch.object(
            QMessageBox, "warning", return_value=QMessageBox.Ok
        ) as warning:
            self.window._on_update_download_failed("网络中断")
        self.assertFalse(self.window._update_downloading)
        self.assertEqual(self.window.update_button.text(), "下载新版本")
        self.assertTrue(self.window.update_button.isEnabled())
        self.assertTrue(warning.called)

    def test_update_failure_restart_shows_message(self) -> None:
        with mock.patch.object(
            QMessageBox, "warning", return_value=QMessageBox.Ok
        ) as warning:
            self.window.show_update_failure(2)
        self.assertTrue(warning.called)
        self.assertIn("2", warning.call_args[0][2])
        self.assertIn("releases/latest", warning.call_args[0][2])


if __name__ == "__main__":
    unittest.main(verbosity=2)
