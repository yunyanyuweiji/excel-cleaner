# -*- coding: utf-8 -*-
"""活动助手核心逻辑测试。"""

from __future__ import annotations

import tempfile
import threading
import unittest
from pathlib import Path

from openpyxl import load_workbook

from excel_activity_core import (
    ACTIVITY_MAX_ROWS,
    ActivityConfig,
    ActivityHeaderError,
    activity_output_stem,
    process_activity_workbook,
    simplify_activity_stem,
    split_activity_workbook,
    validate_activity_headers,
)
from excel_cleaner_core import ProcessInterruptedError

from tests.workbook_factory import build_activity_workbook


class ActivityCoreTest(unittest.TestCase):
    def setUp(self) -> None:
        self.tempdir = tempfile.TemporaryDirectory()
        self.root = Path(self.tempdir.name)
        self.input_path = build_activity_workbook(self.root / "活动样例.xlsx")
        self.output_path = self.root / "活动样例_cleaned.xlsx"

    def tearDown(self) -> None:
        self.tempdir.cleanup()

    def test_header_validation_accepts_activity_template(self) -> None:
        self.assertEqual(validate_activity_headers(self.input_path), [])

    def test_header_validation_names_file_and_column(self) -> None:
        workbook = load_workbook(self.input_path)
        workbook["Template"]["C1"] = "Wrong C Header"
        workbook.save(self.input_path)
        workbook.close()

        errors = validate_activity_headers(self.input_path)
        self.assertEqual(len(errors), 1)
        self.assertIn("活动样例.xlsx", errors[0])
        self.assertIn("C 列", errors[0])
        self.assertIn("Activity base price-USD", errors[0])

    def test_process_caps_deletes_and_updates_quantity(self) -> None:
        result = process_activity_workbook(self.input_path, self.output_path)

        self.assertTrue(self.output_path.exists())
        self.assertEqual(result.data_rows_before, 7)
        self.assertEqual(result.data_rows_after, 5)
        self.assertEqual(result.deleted_rows, 2)
        self.assertEqual(result.c_capped_rows, 4)
        self.assertEqual(result.c_blank_rows, 1)
        self.assertEqual(result.d_updated_rows, 7)
        self.assertEqual(result.warnings, [])

        workbook = load_workbook(self.output_path, data_only=True)
        sheet = workbook["Template"]
        self.assertEqual(sheet.max_row, 7)
        self.assertEqual([sheet[f"C{row}"].value for row in range(3, 7)], [3.2] * 4)
        self.assertIsNone(sheet["C7"].value)
        # 活动模板的 D/F 合并会展开并逐行填充，Temu 上传时每一行都有值。
        self.assertEqual(sheet["D3"].value, 3000)
        self.assertEqual(sheet["D4"].value, 3000)
        self.assertEqual(sheet["D5"].value, 3000)
        self.assertEqual(sheet["D6"].value, 3000)
        self.assertEqual(sheet["D7"].value, 3000)
        self.assertEqual({str(item) for item in sheet.merged_cells.ranges}, set())
        self.assertEqual(
            [sheet[f"F{row}"].value for row in range(3, 8)],
            ["keep", "keep", "delete", "keep", "blank keep"],
        )
        workbook.close()

    def test_custom_threshold_and_replacement(self) -> None:
        result = process_activity_workbook(
            self.input_path,
            self.output_path,
            config=ActivityConfig(c_threshold=5.0, c_replacement=4.5, d_value=1234),
        )
        self.assertEqual(result.data_rows_before, 7)
        self.assertEqual(result.data_rows_after, 2)  # 6.0 与空值保留
        self.assertEqual(result.deleted_rows, 5)
        self.assertEqual(result.c_capped_rows, 1)

        workbook = load_workbook(self.output_path, data_only=True)
        sheet = workbook["Template"]
        self.assertEqual(sheet["C3"].value, 4.5)
        self.assertIsNone(sheet["C4"].value)
        self.assertEqual(sheet["D3"].value, 1234)
        workbook.close()

    def test_header_error_inside_process_raises(self) -> None:
        workbook = load_workbook(self.input_path)
        workbook["Template"]["D1"] = "Not quantity"
        workbook.save(self.input_path)
        workbook.close()

        with self.assertRaises(ActivityHeaderError):
            process_activity_workbook(self.input_path, self.output_path)
        self.assertFalse(self.output_path.exists())

    def test_stop_before_processing_does_not_save(self) -> None:
        stop = threading.Event()
        stop.set()
        with self.assertRaises(ProcessInterruptedError):
            process_activity_workbook(
                self.input_path, self.output_path, stop_event=stop
            )
        self.assertFalse(self.output_path.exists())

    def test_activity_output_stem_removes_template_prefix(self) -> None:
        stem = "Downloads_Bulk_Upload_Template_741070853114375_Lightning_Deals_1000000834874"
        self.assertEqual(
            simplify_activity_stem(stem),
            "Lightning_Deals_1000000834874",
        )
        self.assertEqual(
            activity_output_stem(Path(f"{stem}.xlsx")),
            "Lightning_Deals_1000000834874",
        )

    def test_split_activity_workbook_into_numbered_files(self) -> None:
        result = process_activity_workbook(self.input_path, self.output_path)
        self.assertEqual(result.data_rows_after, 5)

        split_dir = self.root / "split"
        split_dir.mkdir()
        outputs = split_activity_workbook(
            self.output_path,
            split_dir,
            "Activity",
            max_rows=2,
        )
        self.assertEqual([path.name for path in outputs], [
            "Activity_cleaned_1.xlsx",
            "Activity_cleaned_2.xlsx",
            "Activity_cleaned_3.xlsx",
        ])
        self.assertEqual(sum(load_workbook(path)["Template"].max_row - 2 for path in outputs), 5)
        for path in outputs:
            workbook = load_workbook(path)
            self.assertEqual(
                workbook.sheetnames,
                ["Instructions", "Data Definitions", "Template"],
            )
            self.assertLessEqual(workbook["Template"].max_row - 2, 2)
            workbook.close()


if __name__ == "__main__":
    unittest.main()
