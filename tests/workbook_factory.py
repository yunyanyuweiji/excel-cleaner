# -*- coding: utf-8 -*-
"""测试与示例数据共用的工作簿生成器。"""

from __future__ import annotations

from pathlib import Path
from typing import Iterable, Mapping, Optional

from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation


HEADERS = {
    "D": "Image",
    "E": "External product ID",
    "F": "Variation",
    "G": "Product status",
    "H": "Category",
    "I": "Current base price",
    "J": "Recommended base price",
    "K": "Date created",
    "L": "Action",
    "M": "New base price",
    "N": "Reasons",
    "O": "Hyperlink",
}

DESCRIPTIONS = {
    "D": "Product image",
    "E": "External product ID is a kind of globally recognized code used to uniquely identify products in commerce.",
    "F": "Displays the variation information corresponding to the order.",
    "G": "Displays the product status corresponding to the SKU IDs (Active, Inactive).",
    "H": "The category corresponding to each product on the Pricing platform.",
    "I": "The current SKU base price.",
    "J": "The recommended base price has been provided based on the product sales status.",
    "K": "The time when the pricing opportunity was generated.",
    "L": 'Select "Accept" to accept the recommended base price.',
    "M": "The new base price you provide after rejecting the platform's recommended base price.",
    "N": "Provide as much information as possible to help us.",
    "O": "Hyperlink to similar products on other platforms.",
}

HEADER_FILL = PatternFill("solid", fgColor="FCE4D6")
HEADER_FONT = Font(name="Microsoft YaHei UI", size=10, bold=True, color="7F3F00")
BODY_FONT = Font(name="Microsoft YaHei UI", size=10)
MUTED_FONT = Font(name="Microsoft YaHei UI", size=9, color="666666")
THIN_GREY = Side(style="thin", color="D9D9D9")
THIN_RED = Side(style="thin", color="FF0000")
RED_BORDER = Border(top=THIN_RED, bottom=THIN_RED, left=THIN_RED, right=THIN_RED)


def build_template_workbook(
    path: str | Path,
    rows: Iterable[Mapping[str, object]],
    *,
    extra_blank_rows: int = 0,
    action_validation: bool = True,
    data_area_merge: bool = False,
    header_row: int = 1,
) -> Path:
    """
    生成与业务模板结构一致的工作簿。

    rows 每项支持:
        sku, variation, status, category, i, j, l, date, new_price, reasons

    默认表头在第 1 行、说明在第 2 行、数据从第 3 行开始（与截图一致）。
    header_row 可用于验证“表头不在固定行”的场景，说明行与数据行紧随其后。
    """
    output = Path(path)
    output.parent.mkdir(parents=True, exist_ok=True)

    workbook = Workbook()
    instructions = workbook.active
    instructions.title = "Instructions"
    instructions["A1"] = "Instructions"
    instructions["A1"].font = Font(bold=True, size=14)
    instructions["A3"] = "1. 打开第三个工作表 Template。"
    instructions["A4"] = "2. 填写 Current base price 和 Recommended base price。"
    instructions["A5"] = "3. 在 Action 列选择 Accept。"

    definitions = workbook.create_sheet("Data Definitions")
    definitions["A1"] = "Data Definitions"
    definitions["A1"].font = Font(bold=True, size=14)
    definitions["A3"] = "Current base price"
    definitions["B3"] = "当前基础价格"
    definitions["A4"] = "Recommended base price"
    definitions["B4"] = "推荐基础价格"

    sheet = workbook.create_sheet("Template")
    description_row = header_row + 1
    data_start_row = header_row + 2

    # 与截图一致：A-C 隐藏，表头、说明、数据的相对位置固定为连续三行。
    for column in ("A", "B", "C"):
        sheet.column_dimensions[column].hidden = True
        sheet.column_dimensions[column].width = 8

    for column, header in HEADERS.items():
        cell = sheet[f"{column}{header_row}"]
        cell.value = header
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        sheet.column_dimensions[column].width = 17 if column not in ("D", "I", "J") else 21

    sheet.row_dimensions[header_row].height = 26
    sheet.row_dimensions[description_row].height = 62
    for column, description in DESCRIPTIONS.items():
        cell = sheet[f"{column}{description_row}"]
        cell.value = description
        cell.font = MUTED_FONT
        cell.alignment = Alignment(vertical="top", wrap_text=True)

    row_count = description_row
    for offset, data in enumerate(rows):
        row = data_start_row + offset
        row_count = row
        sheet.cell(row=row, column=4, value=data.get("image", "IMG"))
        sheet.cell(row=row, column=5, value=data.get("sku"))
        sheet.cell(row=row, column=6, value=data.get("variation", "black/M"))
        sheet.cell(row=row, column=7, value=data.get("status", "Active"))
        sheet.cell(row=row, column=8, value=data.get("category", "Men's T-Shirts"))
        sheet.cell(row=row, column=9, value=data.get("i"))
        sheet.cell(row=row, column=10, value=data.get("j"))
        sheet.cell(row=row, column=11, value=data.get("date", "2026-04-23 10:29:07"))
        sheet.cell(row=row, column=12, value=data.get("l"))
        sheet.cell(row=row, column=13, value=data.get("new_price"))
        sheet.cell(row=row, column=14, value=data.get("reasons"))
        sheet.cell(row=row, column=15, value=data.get("hyperlink"))

        for column in range(4, 16):
            cell = sheet.cell(row=row, column=column)
            cell.font = BODY_FONT
            cell.alignment = Alignment(vertical="center")

        sheet.cell(row=row, column=9).number_format = "0.00"
        sheet.cell(row=row, column=10).number_format = "0.00"
        sheet.row_dimensions[row].height = 20

    last_row = row_count + extra_blank_rows
    sheet.auto_filter.ref = f"A{header_row}:O{max(last_row, data_start_row)}"
    sheet.freeze_panes = f"A{data_start_row}"

    if action_validation:
        validation = DataValidation(
            type="list",
            formula1='"Accept,Reject"',
            allow_blank=True,
            showErrorMessage=True,
            errorTitle="Action",
            error="请选择 Accept 或 Reject。",
            promptTitle="Action",
            prompt="从下拉列表中选择 Accept。",
        )
        validation.add(f"L{data_start_row}:L{data_start_row + 197}")
        sheet.add_data_validation(validation)

    # 用条件格式模拟截图里 Action 空白单元格的红色边框，顺便验证删除行后
    # 条件格式范围会被同步移动。
    sheet.conditional_formatting.add(
        f"L{data_start_row}:L{data_start_row + 197}",
        FormulaRule(formula=[f'$L{data_start_row}=""'], border=RED_BORDER, stopIfTrue=False),
    )

    if data_area_merge:
        sheet.merge_cells(f"L{data_start_row}:M{data_start_row}")

    sheet.sheet_view.showGridLines = False
    workbook.active = 0
    workbook.save(output)
    workbook.close()
    return output


def build_activity_workbook(path: str | Path) -> Path:
    """生成活动助手测试工作簿：第三表 Template，C/D 表头和大面积合并。"""
    output = Path(path)
    output.parent.mkdir(parents=True, exist_ok=True)
    workbook = Workbook()
    instructions = workbook.active
    instructions.title = "Instructions"
    instructions["A1"] = "Instructions"
    definitions = workbook.create_sheet("Data Definitions")
    definitions["A1"] = "Data Definitions"
    sheet = workbook.create_sheet("Template")

    headers = {
        "A": "SKU",
        "B": "Product",
        "C": "Activity base price-USD",
        "D": "Activity quantity",
        "E": "Note",
        "F": "Activity note",
    }
    for column, header in headers.items():
        cell = sheet[f"{column}1"]
        cell.value = header
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        sheet.column_dimensions[column].width = 24

    descriptions = {
        "A": "SKU",
        "B": "Product name",
        "C": "Current activity price in USD",
        "D": "Activity quantity",
        "E": "Extra",
        "F": "Activity note",
    }
    for column, description in descriptions.items():
        sheet[f"{column}2"] = description

    # C 值：4.0/3.5 保留并封顶；2.0/1.5 删除；3.2 边界保留；空值保留。
    rows = (
        ("A-1", "Product 1", "4.0", 5, "x", "keep"),
        ("A-2", "Product 2", "3.5", 5, "x", "keep"),
        ("A-3", "Product 3", "2.0", 5, "x", "delete"),
        ("A-4", "Product 4", "3.2", 5, "x", "keep"),
        ("A-5", "Product 5", "1.5", 5, "x", "delete"),
        ("A-6", "Product 6", "6.0", 5, "x", "keep"),
        ("A-7", "Product 7", None, 5, "x", "blank keep"),
    )
    for offset, row in enumerate(rows, start=3):
        for column, value in enumerate(row, start=1):
            sheet.cell(row=offset, column=column, value=value)

    # 活动模板的 D/F 竖向合并：3-4 行应保留，5-6 行跨删除行应拆分/移除。
    sheet.merge_cells("D3:D4")
    sheet.merge_cells("F3:F4")
    sheet.merge_cells("D5:D6")
    sheet.merge_cells("F5:F6")
    sheet.freeze_panes = "A3"
    sheet.sheet_view.showGridLines = False
    workbook.active = 0
    workbook.save(output)
    workbook.close()
    return output
