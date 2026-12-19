# -*- coding: utf-8 -*-
"""核价助手清洗核心测试。运行：python -m unittest discover -s tests -v"""

from __future__ import annotations

import os
import re
import sys
import tempfile
import threading
import unittest
import zipfile
from pathlib import Path
from unittest import mock

from openpyxl import Workbook, load_workbook

PROJECT_DIR = Path(__file__).resolve().parents[1]
if str(PROJECT_DIR) not in sys.path:
    sys.path.insert(0, str(PROJECT_DIR))

import excel_cleaner_core as core  # noqa: E402

try:
    from tests.workbook_factory import build_template_workbook
except ModuleNotFoundError:  # 直接运行 tests/test_core.py 时
    from workbook_factory import build_template_workbook


def _inject_cached_values(path: Path, values: dict[str, object]) -> None:
    """给公式单元格写入 Excel 缓存值（openpyxl 自身不会计算公式）。"""
    sheet_xml = "xl/worksheets/sheet3.xml"
    with zipfile.ZipFile(path) as archive:
        contents = {
            item.filename: archive.read(item.filename)
            for item in archive.infolist()
        }
    xml = contents[sheet_xml].decode("utf-8")

    for coordinate, value in values.items():
        pattern = re.compile(
            r'<c r="' + re.escape(coordinate) + r'"(?P<attrs>[^>]*)>'
            r"(?P<body>.*?)</c>",
            re.S,
        )

        def replace(match: re.Match) -> str:
            body = match.group("body")
            if re.search(r"<v\s*/>|<v>.*?</v>", body, re.S):
                body = re.sub(
                    r"<v\s*/>|<v>.*?</v>",
                    f"<v>{value}</v>",
                    body,
                    count=1,
                    flags=re.S,
                )
            else:
                body += f"<v>{value}</v>"
            return (
                f'<c r="{coordinate}"{match.group("attrs")}>{body}</c>'
            )

        xml, count = pattern.subn(replace, xml, count=1)
        if count != 1:
            raise AssertionError(f"未在 sheet XML 中找到公式单元格 {coordinate}")

    contents[sheet_xml] = xml.encode("utf-8")
    # 测试用文件：内容已全部读入内存，直接重写源文件，避免 Windows 文件占用。
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
        for name, data in contents.items():
            archive.writestr(name, data)


class CleanerCoreTest(unittest.TestCase):
    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory(prefix="excel-cleaner-test-")
        self.root = Path(self.temp.name)

    def tearDown(self) -> None:
        self.temp.cleanup()

    def _build(self, name: str, rows, **kwargs) -> tuple[Path, Path]:
        source = self.root / f"{name}.xlsx"
        output = self.root / f"{name}_out.xlsx"
        build_template_workbook(source, rows, **kwargs)
        return source, output

    def _process(self, source: Path, output: Path, **kwargs) -> core.CleanResult:
        return core.process_workbook(source, output, **kwargs)

    def test_full_new_flow_and_stats(self) -> None:
        rows = [
            {"sku": "D1", "i": "3.73", "j": "2.99"},          # 仅低价规则删除
            {"sku": "D2", "i": "11.00", "j": "3.10"},         # 供货价/活动价规则删除
            {"sku": "K1", "i": 11.0, "j": 3.20, "l": "Reject"},  # 保留，覆盖
            {"sku": "K2", "i": 12, "j": 3.2},                 # 保留
            {"sku": "D3", "i": 9, "j": 2.5, "l": "   "},      # 低价规则删除
            {"sku": "D4", "i": 11.0, "j": 2.80},              # 两规则重叠，只计一次
            {"sku": "K3", "i": "bad", "j": "3.15"},           # 保留，非法值跳过
            {"sku": "K4", "i": "9.00", "j": "3.01"},          # 保留
            {"sku": "K5", "i": 11.0, "j": 3.25, "l": "New proposal"},  # 保留，覆盖
            {"sku": "D5", "i": 11.0, "j": 3.19},              # 严格小于，删除
            {"sku": "D6", "i": 5, "j": 3.0},                  # 等于低价，删除
            {"sku": "K6", "i": 5, "j": 3.0001},               # 刚高于低价，保留
            {"sku": "D7", "i": 5, "j": "2.50"},               # 文本数字，低价删除
            {"sku": "K7", "i": 5, "j": 3.5, "l": "Accept"},   # 保留且不改写
            {"sku": "K8", "i": 11.0, "j": 3.2},               # 等于活动价，保留
        ]
        source, output = self._build("full", rows)
        progress = []
        with self.assertLogs("excel_cleaner.core", level="INFO") as captured:
            result = self._process(
                source,
                output,
                progress=lambda pct, msg: progress.append((pct, msg)),
            )
        log_text = "\n".join(captured.output)

        self.assertEqual(result.header_row, 1)
        self.assertEqual(result.description_row, 2)
        self.assertEqual(result.data_start_row, 3)
        self.assertEqual(result.col_i_letter, "I")
        self.assertEqual(result.col_j_letter, "J")
        self.assertEqual(result.col_l_letter, "L")
        self.assertEqual(result.data_rows_before, 15)
        self.assertEqual(result.deleted_condition_rows, 3)
        self.assertEqual(result.deleted_low_price_rows, 4)
        self.assertEqual(result.deleted_rows, 7)
        self.assertEqual(result.accept_rows, 8)
        self.assertEqual(result.accept_written, 7)
        self.assertEqual(result.data_rows_after, 8)
        self.assertEqual(result.invalid_cells, 1)
        self.assertGreater(result.converted_cells, 0)
        self.assertEqual(result.numeric_cells, 29)

        self.assertTrue(progress)
        percentages = [pct for pct, _msg in progress]
        self.assertEqual(percentages, sorted(percentages))
        self.assertEqual(percentages[-1], 100)
        self.assertIn("步骤 1/4", log_text)
        self.assertIn("步骤 4/4", log_text)
        self.assertIn("合计删除 7 行", log_text)

        workbook = load_workbook(output)
        try:
            self.assertEqual(workbook.active.title, "Template")
            sheet = workbook["Template"]
            self.assertEqual(
                [sheet.cell(row=row, column=5).value for row in range(3, 11)],
                ["K1", "K2", "K3", "K4", "K5", "K6", "K7", "K8"],
            )
            self.assertEqual(
                [sheet.cell(row=row, column=12).value for row in range(3, 11)],
                ["Accept"] * 8,
            )
            self.assertEqual(sheet["I5"].value, "bad")
            self.assertAlmostEqual(sheet["J5"].value, 3.15)
            self.assertAlmostEqual(sheet["J7"].value, 3.25)
            self.assertEqual(sheet["L5"].value, "Accept")
            self.assertEqual(sheet["L9"].value, "Accept")
            self.assertEqual(sheet.max_row, 10)
            self.assertEqual(sheet["I1"].fill.fgColor.rgb, "00FCE4D6")
        finally:
            workbook.close()

    def test_header_detection_dynamic_rows_and_columns(self) -> None:
        source = self.root / "dynamic_header.xlsx"
        output = self.root / "dynamic_header_out.xlsx"
        workbook = Workbook()
        workbook.active.title = "Instructions"
        workbook.create_sheet("Data Definitions")
        sheet = workbook.create_sheet("Template")
        # 表头不在第 1 行，列也不在 I/J/L；包含大小写与多余空格。
        sheet["K5"] = "  current   base PRICE  "
        sheet["L5"] = "Recommended  base price"
        sheet["M5"] = " action "
        sheet["K6"] = "当前基础价格说明"
        sheet["L6"] = "推荐基础价格说明"
        sheet["M6"] = "Action 说明"
        data = [
            ("DYN-1", 11.0, 3.10, "Keep"),
            ("DYN-2", 12.0, 3.50, "Reject"),
            ("DYN-3", 11.0, 3.20, None),
        ]
        for offset, (sku, i_value, j_value, action) in enumerate(data):
            row = 7 + offset
            sheet.cell(row=row, column=1, value=sku)
            sheet.cell(row=row, column=11, value=i_value)
            sheet.cell(row=row, column=12, value=j_value)
            sheet.cell(row=row, column=13, value=action)
        workbook.save(source)
        workbook.close()

        result = self._process(source, output)
        self.assertEqual(result.header_row, 5)
        self.assertEqual(result.description_row, 6)
        self.assertEqual(result.data_start_row, 7)
        self.assertEqual(
            (result.col_i_letter, result.col_j_letter, result.col_l_letter),
            ("K", "L", "M"),
        )
        self.assertEqual(result.deleted_condition_rows, 1)
        self.assertEqual(result.deleted_low_price_rows, 0)
        self.assertEqual(result.accept_rows, 2)

        output_book = load_workbook(output)
        try:
            out = output_book["Template"]
            self.assertEqual(out["A7"].value, "DYN-2")
            self.assertEqual(out["M7"].value, "Accept")
            self.assertEqual(out["A8"].value, "DYN-3")
            self.assertEqual(out["M8"].value, "Accept")
        finally:
            output_book.close()

    def test_header_errors_missing_duplicate_multiple_and_empty(self) -> None:
        source, output = self._build(
            "missing_header",
            [{"sku": "S1", "i": 11, "j": 3.1}],
        )
        workbook = load_workbook(source)
        workbook["Template"]["I1"] = None
        workbook.save(source)
        workbook.close()
        with self.assertRaises(core.CleanerError) as caught:
            self._process(source, output)
        self.assertIn("未找到完整表头行", str(caught.exception))
        self.assertFalse(output.exists())

        source, output = self._build(
            "duplicate_header",
            [{"sku": "S1", "i": 11, "j": 3.1}],
        )
        workbook = load_workbook(source)
        workbook["Template"]["N1"] = "Action"
        workbook.save(source)
        workbook.close()
        with self.assertRaises(core.CleanerError) as caught:
            self._process(source, output)
        message = str(caught.exception)
        self.assertIn("Action", message)
        self.assertIn("出现多次", message)
        self.assertFalse(output.exists())

        source, output = self._build(
            "multiple_headers",
            [{"sku": "S1", "i": 11, "j": 3.1}],
        )
        workbook = load_workbook(source)
        sheet = workbook["Template"]
        sheet["I4"] = "Current base price"
        sheet["J4"] = "Recommended base price"
        sheet["L4"] = "Action"
        workbook.save(source)
        workbook.close()
        with self.assertRaises(core.CleanerError) as caught:
            self._process(source, output)
        self.assertIn("多个表头行", str(caught.exception))

        empty = self.root / "empty.xlsx"
        empty_out = self.root / "empty_out.xlsx"
        workbook = Workbook()
        workbook.active.title = "Instructions"
        workbook.create_sheet("Data Definitions")
        workbook.create_sheet("Template")
        workbook.save(empty)
        workbook.close()
        with self.assertRaises(core.CleanerError) as caught:
            self._process(empty, empty_out)
        self.assertIn("未找到完整表头行", str(caught.exception))
        self.assertFalse(empty_out.exists())

    def test_formula_cache_conversion_and_missing_safe(self) -> None:
        source = self.root / "formula.xlsx"
        output = self.root / "formula_out.xlsx"
        workbook = Workbook()
        workbook.active.title = "Instructions"
        workbook.create_sheet("Data Definitions")
        sheet = workbook.create_sheet("Template")
        for column, text in (
            ("I", "Current base price"),
            ("J", "Recommended base price"),
            ("L", "Action"),
        ):
            sheet[f"{column}1"] = text
        sheet["I3"] = "=10+1"
        sheet["J3"] = "=3.1"
        sheet["I4"] = "=9+0"
        sheet["J4"] = "=3.5"
        sheet["I5"] = "=11"
        sheet["J5"] = "=3.1"
        for row in (3, 4, 5):
            sheet.cell(row=row, column=1, value=f"FORMULA-{row}")
        workbook.save(source)
        workbook.close()
        # 第 3、4 行有缓存；第 5 行故意不写缓存。
        _inject_cached_values(
            source,
            {"I3": 11, "J3": 3.1, "I4": 9, "J4": 3.5},
        )

        result = self._process(source, output)
        self.assertEqual(result.formula_cells, 6)
        self.assertEqual(result.formula_missing, 2)
        self.assertEqual(result.deleted_condition_rows, 1)
        self.assertEqual(result.deleted_rows, 1)
        self.assertEqual(result.accept_rows, 2)
        self.assertTrue(any("缓存" in warning for warning in result.warnings))

        output_book = load_workbook(output)
        try:
            out = output_book["Template"]
            self.assertEqual(out["I3"].value, 9)
            self.assertEqual(out["J3"].value, 3.5)
            self.assertEqual(out["L3"].value, "Accept")
            self.assertEqual(out["I4"].value, "=11")
            self.assertEqual(out["J4"].value, "=3.1")
            self.assertEqual(out["L4"].value, "Accept")
        finally:
            output_book.close()

    def test_text_conversion_and_invalid_values_skip_filtering(self) -> None:
        rows = [
            {"sku": "A", "i": " 11.00 ", "j": " 3.10 "},  # 转换后删除
            {"sku": "B", "i": "9.00", "j": "3.01"},        # 转换后保留
            {"sku": "C", "i": "bad", "j": "3.01"},         # 跳过判断
            {"sku": "D", "i": None, "j": "3.01"},          # 空白跳过判断
            {"sku": "E", "i": 5, "j": "2.50"},             # 仅低价规则删除
        ]
        source, output = self._build("text", rows)
        result = self._process(source, output)
        self.assertEqual(result.deleted_condition_rows, 1)
        self.assertEqual(result.deleted_low_price_rows, 1)
        self.assertEqual(result.deleted_rows, 2)
        self.assertEqual(result.invalid_cells, 1)
        self.assertEqual(result.numeric_cells, 8)
        self.assertGreaterEqual(result.converted_cells, 6)
        self.assertTrue(any("无法转换为数字" in warning for warning in result.warnings))
        self.assertTrue(any("I5" in warning for warning in result.warnings))

        output_book = load_workbook(output)
        try:
            out = output_book["Template"]
            self.assertEqual(
                [out.cell(row=row, column=5).value for row in (3, 4, 5)],
                ["B", "C", "D"],
            )
            self.assertEqual(out["I3"].value, 9)
            self.assertEqual(out["J3"].value, 3.01)
            self.assertEqual(out["I4"].value, "bad")
            self.assertEqual(out["J4"].value, 3.01)
            self.assertIsNone(out["I5"].value)
            self.assertEqual(out["L3"].value, "Accept")
            self.assertEqual(out["L4"].value, "Accept")
            self.assertEqual(out["L5"].value, "Accept")
        finally:
            output_book.close()

    def test_threshold_validation(self) -> None:
        cases = [
            (core.CleanerConfig(supply_price=-1), "供货价不能为负数"),
            (core.CleanerConfig(activity_price=-0.1), "活动价不能为负数"),
            (core.CleanerConfig(low_price=-0.1), "低价不能为负数"),
            (
                core.CleanerConfig(activity_price=2.9, low_price=3.0),
                "活动价必须大于或等于低价",
            ),
            (core.CleanerConfig(supply_price=float("nan")), "供货价必须是有限数字"),
            (core.CleanerConfig(supply_price="abc"), "供货价必须是数字"),
        ]
        for config, expected in cases:
            with self.subTest(expected=expected):
                with self.assertRaises(core.CleanerError) as caught:
                    config.resolve()
                self.assertIn(expected, str(caught.exception))

    def test_custom_three_params_and_boundaries(self) -> None:
        rows = [
            {"sku": "S1", "i": 9, "j": 3.1},   # 自定义供货价=9，删除
            {"sku": "S2", "i": 11, "j": 2.5},  # 仅低价规则删除
            {"sku": "S3", "i": 12, "j": 3.0},  # 等于低价，删除
            {"sku": "S4", "i": 11, "j": 3.4},  # 保留
        ]
        source, output = self._build("custom", rows)
        config = core.CleanerConfig(
            supply_price=9.0, activity_price=3.2, low_price=3.0
        )
        result = self._process(source, output, config=config)
        self.assertEqual(result.deleted_condition_rows, 1)
        self.assertEqual(result.deleted_low_price_rows, 2)
        self.assertEqual(result.deleted_rows, 3)
        self.assertEqual(result.accept_rows, 1)

        output_book = load_workbook(output)
        try:
            out = output_book["Template"]
            self.assertEqual(out["E3"].value, "S4")
            self.assertEqual(out["L3"].value, "Accept")
        finally:
            output_book.close()

    def test_target_is_third_sheet_and_template_fallback(self) -> None:
        source, output = self._build(
            "third_sheet",
            [{"sku": "S1", "i": 11, "j": 3.5}],
        )
        workbook = load_workbook(source)
        try:
            workbook.active = 0
            workbook.save(source)
        finally:
            workbook.close()
        result = self._process(source, output)
        self.assertEqual(result.sheet_position, 3)
        output_book = load_workbook(output)
        try:
            self.assertEqual(output_book.active.title, "Template")
        finally:
            output_book.close()

        fallback = self.root / "single_template.xlsx"
        fallback_out = self.root / "single_template_out.xlsx"
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Template"
        for column, text in (
            ("I", "Current base price"),
            ("J", "Recommended base price"),
            ("L", "Action"),
        ):
            sheet[f"{column}1"] = text
        sheet["I3"] = 11
        sheet["J3"] = 3.5
        sheet["A3"] = "ONLY"
        workbook.save(fallback)
        workbook.close()
        result = self._process(fallback, fallback_out)
        self.assertEqual(result.sheet_position, 1)
        self.assertTrue(
            any("不足 3 个工作表" in warning for warning in result.warnings)
        )
        output_book = load_workbook(fallback_out)
        try:
            self.assertEqual(output_book["Template"]["L3"].value, "Accept")
        finally:
            output_book.close()

    def test_bad_extension_same_input_and_atomic_save(self) -> None:
        bad = self.root / "bad.xls"
        bad.write_bytes(b"not excel")
        with self.assertRaises(core.CleanerError) as caught:
            core.process_workbook(bad, self.root / "bad_out.xlsx")
        self.assertIn(".xlsx", str(caught.exception))

        source, _ = self._build(
            "same_path",
            [
                {"sku": "D", "i": 11, "j": 3.1},
                {"sku": "K", "i": 9, "j": 3.5},
            ],
        )
        result = core.process_workbook(source, source)
        self.assertEqual(result.deleted_rows, 1)
        workbook = load_workbook(source)
        try:
            self.assertEqual(workbook["Template"]["E3"].value, "K")
            self.assertEqual(workbook["Template"]["L3"].value, "Accept")
        finally:
            workbook.close()

        source, output = self._build(
            "atomic",
            [{"sku": "S1", "i": 11, "j": 3.5}],
        )
        output.write_bytes(b"original-target-bytes")
        with mock.patch.object(
            core.os, "replace", side_effect=PermissionError("locked")
        ):
            with self.assertRaises(core.CleanerError) as caught:
                self._process(source, output)
        self.assertIn("无法写入导出文件", str(caught.exception))
        self.assertEqual(output.read_bytes(), b"original-target-bytes")
        self.assertEqual(list(self.root.glob(".excel-cleaner-*.tmp.xlsx")), [])

    def test_merge_blocks_deletion_and_formats_remap(self) -> None:
        source, output = self._build(
            "merge",
            [{"sku": "M1", "i": 11, "j": 3.1}],
            data_area_merge=True,
        )
        with self.assertRaises(core.CleanerError) as caught:
            self._process(source, output)
        self.assertIn("合并单元格", str(caught.exception))
        self.assertFalse(output.exists())

        rows = [
            {"sku": "D1", "i": 11, "j": 3.1},
            {"sku": "K1", "i": 9, "j": 3.5},
            {"sku": "D2", "i": 5, "j": 2.5},
            {"sku": "K2", "i": 9, "j": 3.5},
        ]
        source, output = self._build("formatting", rows)
        result = self._process(source, output)
        self.assertEqual(result.deleted_rows, 2)
        output_book = load_workbook(output)
        try:
            out = output_book["Template"]
            self.assertFalse(out.auto_filter.filterColumn)
            self.assertEqual(out.auto_filter.ref, "A1:O4")
            self.assertEqual(
                [out.cell(row=row, column=5).value for row in (3, 4)],
                ["K1", "K2"],
            )
            validations = out.data_validations.dataValidation
            self.assertEqual(len(validations), 1)
            self.assertIn("Accept", validations[0].formula1)
            validation_ranges = [
                cell_range.coord for cell_range in validations[0].sqref.ranges
            ]
            self.assertIn("L3:L198", validation_ranges)
            cf_ranges = []
            rule_count = 0
            for cf in out.conditional_formatting:
                cf_ranges.extend(r.coord for r in cf.sqref.ranges)
                rule_count += len(cf.rules)
            self.assertEqual(rule_count, 1)
            self.assertIn("L3:L198", cf_ranges)
        finally:
            output_book.close()

    def test_stop_event_aborts_without_saving(self) -> None:
        stop_event = threading.Event()
        stop_event.set()
        source, output = self._build(
            "stop", [{"sku": "S1", "i": 11, "j": 3.5}]
        )
        with self.assertRaises(core.ProcessInterruptedError):
            core.process_workbook(source, output, stop_event=stop_event)
        self.assertFalse(output.exists())

        rows = [
            {"sku": f"R{index}", "i": 11, "j": 3.1}
            for index in range(500)
        ]
        source, output = self._build("stop_mid", rows)
        stop_event = threading.Event()

        def progress(percent: int, _message: str) -> None:
            if percent >= 35:
                stop_event.set()

        with self.assertRaises(core.ProcessInterruptedError):
            core.process_workbook(
                source,
                output,
                progress=progress,
                stop_event=stop_event,
            )
        self.assertFalse(output.exists())

    def test_permission_precheck_never_requires_admin(self) -> None:
        output = self.root / "permission_out.xlsx"
        with mock.patch.object(core.os, "access", return_value=False):
            with self.assertRaises(core.CleanerError) as caught:
                core.ensure_output_writable(output)
        self.assertIn("没有写入权限", str(caught.exception))
        self.assertIn("建议保存到桌面或 D 盘", str(caught.exception))
        self.assertFalse(output.exists())


if __name__ == "__main__":
    unittest.main(verbosity=2)
