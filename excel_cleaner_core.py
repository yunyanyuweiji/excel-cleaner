# -*- coding: utf-8 -*-
"""
Excel 价格表清洗核心逻辑（与界面解耦，可单独测试）。

目标工作表：工作簿中的第 3 个工作表（通常名为 Template）。
表头行与列位置不固定：按表头文字定位
  Current base price / Recommended base price / Action
表头下固定一行说明文字，数据从说明行的下一行开始。

清洗流程：
  1. 将当前基础价格、推荐基础价格两列转换为数字（公式取缓存值）。
  2. 删除同时满足 当前基础价格 = 供货价 且 推荐基础价格 < 活动价 的行。
  3. 删除 推荐基础价格 <= 低价 的行。
  4. 剩余所有行的 Action 都写成 Accept。
每次删除后清除筛选状态。

本模块只依赖 openpyxl，不依赖任何 GUI 库。
"""

from __future__ import annotations

import logging
import math
import os
import re
import tempfile
import threading
import time
from bisect import bisect_right
from collections import OrderedDict
from copy import copy
from dataclasses import dataclass, field
from decimal import Decimal
from pathlib import Path
from typing import Callable, List, Optional, Sequence, Tuple
from zipfile import BadZipFile

from openpyxl import load_workbook
from openpyxl.formatting.formatting import ConditionalFormatting
from openpyxl.utils import (
    column_index_from_string,
    get_column_letter,
    range_boundaries,
)
from openpyxl.utils.exceptions import InvalidFileException
from openpyxl.worksheet.cell_range import CellRange
from openpyxl.worksheet.worksheet import Worksheet


# ---------------------------------------------------------------------------
# 固定业务参数
# ---------------------------------------------------------------------------
DATA_START_ROW = 3                 # 活动助手与旧调用使用的默认数据起始行
TARGET_SHEET_POSITION = 3          # 用户要求：处理第 3 个工作表
TARGET_SHEET_NAME = "Template"     # 第 3 个表通常叫 Template
ACCEPT = "Accept"
I_COMPARE_TOLERANCE = 1e-9

# 核价助手通过这三个表头文字定位列，不再使用固定列字母。
HEADER_CURRENT_PRICE = "Current base price"
HEADER_RECOMMENDED_PRICE = "Recommended base price"
HEADER_ACTION = "Action"
REQUIRED_HEADERS = (
    HEADER_CURRENT_PRICE,
    HEADER_RECOMMENDED_PRICE,
    HEADER_ACTION,
)
PERMISSION_MESSAGE = (
    "目标文件夹没有写入权限，请更换导出位置（建议保存到桌面或 D 盘）"
)

ProgressCallback = Callable[[int, str], None]
StopEvent = Optional[threading.Event]
logger = logging.getLogger("excel_cleaner.core")


class CleanerError(Exception):
    """可直接展示给用户的业务错误。"""


class ProcessInterruptedError(CleanerError):
    """用户主动中止处理时抛出；此时还没有保存任何输出文件。"""


@dataclass(frozen=True)
class CleanerConfig:
    """
    核价助手界面可配置的三个参数。

    供货价：当前基础价格列需要等于的数值；
    活动价：推荐基础价格列需要严格小于的数值；
    低价：推荐基础价格列小于等于时整行删除的数值。
    所有参数必须为有限且非负的数字。
    """

    supply_price: float = 11.0          # I == supply_price 且 J < activity_price
    activity_price: float = 3.2         # J < activity_price
    low_price: float = 3.0              # J <= low_price

    def resolve(self) -> "ResolvedCleanerConfig":
        """校验配置并返回内部使用的阈值。"""
        supply_price = _finite_number(self.supply_price, "供货价")
        activity_price = _finite_number(self.activity_price, "活动价")
        low_price = _finite_number(self.low_price, "低价")
        for label, value in (
            ("供货价", supply_price),
            ("活动价", activity_price),
            ("低价", low_price),
        ):
            if value < 0:
                raise CleanerError(f"{label}不能为负数。")
        if activity_price < low_price:
            raise CleanerError("活动价必须大于或等于低价。")

        return ResolvedCleanerConfig(
            supply_price=supply_price,
            activity_price=activity_price,
            low_price=low_price,
        )


@dataclass(frozen=True)
class ResolvedCleanerConfig:
    """CleanerConfig.resolve() 的结果，供核心逻辑直接使用。"""

    supply_price: float
    activity_price: float
    low_price: float


@dataclass(frozen=True)
class HeaderLayout:
    """按表头文字定位得到的行列信息。"""

    header_row: int
    description_row: int
    data_start_row: int
    col_i: int
    col_j: int
    col_l: int
    col_i_letter: str
    col_j_letter: str
    col_l_letter: str


def _normalize_header_text(value: object) -> str:
    """表头匹配前统一处理：首尾空格、连续空格（含全角空格）、大小写。"""
    if value is None:
        return ""
    return re.sub(r"\s+", " ", str(value)).strip().casefold()


_NORMALIZED_REQUIRED_HEADERS = {
    _normalize_header_text(label): label for label in REQUIRED_HEADERS
}


def locate_header_layout(ws: Worksheet) -> HeaderLayout:
    """
    在工作表中查找同时包含三个必需表头的表头行。

    匹配忽略大小写、首尾空格和多余空格；找不到、同一表头出现多次、
    或有多个表头行时抛出 CleanerError，绝不猜测。表头下方固定一行
    说明文字，数据从说明行的下一行开始。
    """
    matches: dict[int, dict[str, list[int]]] = {}
    cells = getattr(ws, "_cells", None)
    if isinstance(cells, dict):
        cell_iter = cells.values()
    else:
        cell_iter = (cell for row in ws.iter_rows() for cell in row)

    for cell in cell_iter:
        value = cell.value
        if not isinstance(value, str):
            continue
        label = _NORMALIZED_REQUIRED_HEADERS.get(_normalize_header_text(value))
        if label is None:
            continue
        row_matches = matches.setdefault(cell.row, {})
        row_matches.setdefault(label, []).append(cell.column)

    candidates = [
        row for row, roles in matches.items()
        if all(roles.get(label) for label in REQUIRED_HEADERS)
    ]
    if not candidates:
        expected = "、".join(f"“{label}”" for label in REQUIRED_HEADERS)
        raise CleanerError(
            f"工作表“{ws.title}”中未找到完整表头行：需要同一行同时包含 {expected}。"
            "表头匹配忽略大小写与多余空格，请核对表头文字后重试。"
        )
    if len(candidates) > 1:
        rows = "、".join(str(row) for row in sorted(candidates))
        raise CleanerError(
            f"工作表“{ws.title}”检测到多个表头行（第 {rows} 行），"
            "无法确定使用哪一行，请删除多余表头后重试。"
        )

    header_row = candidates[0]
    roles = matches[header_row]
    for label in REQUIRED_HEADERS:
        columns = roles[label]
        if len(columns) != 1:
            letters = "、".join(get_column_letter(col) for col in sorted(columns))
            raise CleanerError(
                f"工作表“{ws.title}”第 {header_row} 行中表头“{label}”"
                f"出现多次（{letters} 列），无法确定使用哪一列。"
            )

    col_i = roles[HEADER_CURRENT_PRICE][0]
    col_j = roles[HEADER_RECOMMENDED_PRICE][0]
    col_l = roles[HEADER_ACTION][0]
    if len({col_i, col_j, col_l}) != 3:
        raise CleanerError(
            f"工作表“{ws.title}”第 {header_row} 行的三个表头不能位于同一列。"
        )
    return HeaderLayout(
        header_row=header_row,
        description_row=header_row + 1,
        data_start_row=header_row + 2,
        col_i=col_i,
        col_j=col_j,
        col_l=col_l,
        col_i_letter=get_column_letter(col_i),
        col_j_letter=get_column_letter(col_j),
        col_l_letter=get_column_letter(col_l),
    )


def _parse_column_letter(value: object, label: str) -> Tuple[int, str]:
    """把 I / AA / XFD 这样的列名转换成 (列号, 规范大写列名)。"""
    text = str(value or "").strip().upper()
    if not text:
        raise CleanerError(f"{label}不能为空，请填写 Excel 列字母，例如 I。")
    if not re.fullmatch(r"[A-Z]{1,3}", text):
        raise CleanerError(f"{label}格式不正确：{text}。请填写 A～XFD 的列字母。")
    try:
        index = column_index_from_string(text)
    except ValueError as exc:
        raise CleanerError(
            f"{label}格式不正确：{text}。请填写 A～XFD 的列字母。"
        ) from exc
    if not 1 <= index <= 16384:
        raise CleanerError(f"{label}超出 Excel 列范围：{text}。")
    return index, get_column_letter(index)


def _finite_number(value: object, label: str) -> float:
    """把界面传来的阈值转成有限浮点数。"""
    try:
        number = float(value)
    except (TypeError, ValueError, OverflowError) as exc:
        raise CleanerError(f"{label}必须是数字。") from exc
    if not math.isfinite(number):
        raise CleanerError(f"{label}必须是有限数字。")
    return number


def _check_stop(stop_event: StopEvent) -> None:
    """在耗时循环和每一轮开始处检查停止标志。"""
    if stop_event is not None and stop_event.is_set():
        logger.warning("检测到用户停止请求，立即中止且不保存文件")
        raise ProcessInterruptedError("用户已中止处理，未保存任何更改。")


@dataclass
class CleanResult:
    input_path: Path
    output_path: Path
    sheet_name: str
    sheet_position: int
    data_rows_before: int
    data_rows_after: int = 0

    header_row: int = 0
    description_row: int = 0
    data_start_row: int = 0
    col_i_letter: str = ""
    col_j_letter: str = ""
    col_l_letter: str = ""

    numeric_cells: int = 0             # I/J 中最终识别为数字的单元格数
    converted_cells: int = 0           # 实际发生类型/格式转换的单元格数
    invalid_cells: int = 0             # 无法转为数字而保留原值的单元格数
    formula_cells: int = 0             # I/J 中的公式单元格数
    formula_missing: int = 0           # 公式没有缓存值的次数

    deleted_condition_rows: int = 0    # 规则一删除：I=供货价 且 J<活动价
    deleted_low_price_rows: int = 0    # 规则二删除（规则一之后剩余中）：J<=低价
    deleted_rows: int = 0              # 合计删除行数
    accept_rows: int = 0               # 剩余并写入 Accept 的数据行数
    accept_written: int = 0            # 实际发生改变的 Action 单元格数

    warnings: List[str] = field(default_factory=list)
    elapsed_seconds: float = 0.0
    _invalid_samples: List[str] = field(default_factory=list, repr=False)
    _formula_missing_samples: List[str] = field(default_factory=list, repr=False)


# ---------------------------------------------------------------------------
# 小工具
# ---------------------------------------------------------------------------
def _emit(progress: Optional[ProgressCallback], pct: int, message: str) -> None:
    """安全地发送进度，界面回调异常不应中断业务处理。"""
    normalized = max(0, min(100, int(pct)))
    # 进度节点本身就是诊断日志的时间线：卡死时最后一条日志能说明停在哪一步。
    logger.info("进度 %d%% | %s", normalized, message)
    if progress is None:
        return
    try:
        progress(normalized, message)
    except Exception:
        pass


def _is_blank(value: object) -> bool:
    if value is None:
        return True
    if isinstance(value, str):
        return not value.strip()
    return False


_CURRENCY_CHARS = "$￥¥€£"
_TRAILING_CURRENCY_WORDS = re.compile(r"(?:元|rmb|cny)\s*$", re.IGNORECASE)


def _to_number(value: object) -> Optional[float]:
    """
    把价格值安全转换为有限浮点数。

    - 支持 int/float/Decimal，以及带千分位、货币符号、空格的文本；
    - 支持会计格式的括号负数，例如 (1,234.50)；
    - 空值、日期、布尔值、百分比、N/A、"--" 等一律返回 None，由调用方跳过。
    """
    if value is None or isinstance(value, bool):
        return None

    if isinstance(value, (int, float, Decimal)):
        try:
            number = float(value)
        except (TypeError, ValueError, OverflowError):
            return None
        return number if math.isfinite(number) else None

    if not isinstance(value, str):
        return None

    text = value.strip()
    if not text:
        return None

    negative = text.startswith("(") and text.endswith(")")
    if negative:
        text = text[1:-1].strip()

    # 去掉空格、千分位逗号、货币符号和常见后缀
    text = (
        text.replace("\u00a0", "")
        .replace("\u3000", "")
        .replace(" ", "")
        .replace(",", "")
        .replace("，", "")
    )
    text = text.strip(_CURRENCY_CHARS)
    text = _TRAILING_CURRENCY_WORDS.sub("", text)
    text = text.strip(_CURRENCY_CHARS)

    if not text or text.endswith("%") or text.startswith("+"):
        text = text[1:] if text.startswith("+") else text
        if not text:
            return None

    try:
        number = float(text)
    except (TypeError, ValueError, OverflowError):
        return None

    if not math.isfinite(number):
        return None
    return -number if negative else number


def _cell_at(ws: Worksheet, row: int, column: int):
    """
    读取已存在的单元格，不创建空白单元格。

    openpyxl 的 ws.cell() 在读取时也可能创建 Cell 对象，大表会无谓膨胀。
    这里优先用其内部的 _cells 字典；若版本变化则退回公开接口。
    """
    cells = getattr(ws, "_cells", None)
    if isinstance(cells, dict):
        cell = cells.get((row, column))
        if cell is not None:
            return cell
        # 兼容不同 openpyxl 版本的内部键形式。
        return cells.get(f"{get_column_letter(column)}{row}")
    try:
        return ws.cell(row=row, column=column)
    except Exception:
        return None


def _collect_data_rows(
    ws: Worksheet, start_row: int = DATA_START_ROW
) -> List[int]:
    """
    返回指定起始行起“有任何非空内容”的行号。

    只考虑有值的单元格，不处理仅有格式的空白行；这样不会向模板末尾
    成千上万个空白格式行写入 Accept。默认起始行为第 3 行（活动助手），
    核价助手传入表头说明行之后的下一行。
    """
    start = max(1, int(start_row))
    cells = getattr(ws, "_cells", None)
    if isinstance(cells, dict):
        rows = set()
        for cell in cells.values():
            if cell.row >= start and not _is_blank(cell.value):
                rows.add(cell.row)
        return sorted(rows)

    rows = []
    for row_index, values in enumerate(
        ws.iter_rows(min_row=start, values_only=True),
        start=start,
    ):
        if any(not _is_blank(value) for value in values):
            rows.append(row_index)
    return rows


def _normalize_price_cell(cell) -> Tuple[str, Optional[float]]:
    """
    将单个 I/J 单元格规范化为浮点数。

    返回 (状态, 数字)：
      blank / formula / invalid / numeric
    公式保留不覆盖（openpyxl 无法计算公式），筛选时使用缓存值。
    """
    raw = cell.value
    if _is_blank(raw):
        return "blank", None
    if cell.data_type == "f":
        return "formula", None

    number = _to_number(raw)
    if number is None:
        return "invalid", None

    changed = not isinstance(raw, float) or not math.isfinite(raw)
    if changed:
        cell.value = number
        # 文本型价格转成数字后，若原来是一般/文本格式，用两位小数显示，
        # 避免 11.00 变成 11。其他自定义格式保持不变。
        if isinstance(raw, str) and str(cell.number_format).strip() in ("General", "@"):
            cell.number_format = "0.00"
    return "numeric", number


class _FormulaValueReader:
    """
    公式缓存值读取器。

    openpyxl 以 data_only=False 打开时可保留公式，但读不到计算结果；
    以 data_only=True 打开可读取 Excel 保存时缓存的结果。这里按需加载
    第二个工作簿，只用于筛选判断，不会写回，也不会覆盖公式。
    """

    def __init__(self, path: Path, sheet_position: int, sheet_title: str) -> None:
        self.path = path
        self.sheet_position = sheet_position
        self.sheet_title = sheet_title
        self.workbook = None
        self.worksheet = None
        self.failed = False

    def _load(self) -> None:
        if self.workbook is not None or self.failed:
            return
        try:
            self.workbook = load_workbook(
                filename=str(self.path), data_only=True, read_only=False
            )
            if self.sheet_title in self.workbook.sheetnames:
                self.worksheet = self.workbook[self.sheet_title]
            elif len(self.workbook.worksheets) >= self.sheet_position:
                self.worksheet = self.workbook.worksheets[self.sheet_position - 1]
            else:
                self.worksheet = None
        except Exception:
            self.failed = True
            self.worksheet = None

    def value(self, row: int, column: int):
        self._load()
        if self.worksheet is None:
            return None
        cell = _cell_at(self.worksheet, row, column)
        return cell.value if cell is not None else None

    def close(self) -> None:
        if self.workbook is not None:
            try:
                self.workbook.close()
            except Exception:
                pass
            self.workbook = None
            self.worksheet = None


def _read_filter_number(
    ws: Worksheet,
    row: int,
    column: int,
    formula_reader: _FormulaValueReader,
    result: CleanResult,
    *,
    count_missing: bool = True,
) -> Optional[float]:
    """读取用于筛选的数字；公式使用缓存值。"""
    cell = _cell_at(ws, row, column)
    if cell is None:
        return None
    if cell.data_type == "f":
        cached = formula_reader.value(row, column)
        number = _to_number(cached)
        if number is None and count_missing:
            result.formula_missing += 1
        return number
    return _to_number(cell.value)


def _convert_price_cell(
    cell,
    formula_reader: _FormulaValueReader,
    result: CleanResult,
) -> Optional[float]:
    """
    把 I/J 单元格转换为数字并写回。

    - 公式：读取 Excel 缓存结果并写成数字（原公式被替换）；读不到缓存时
      保留原公式，计入 formula_missing 并记录坐标。
    - 文本型数字：写成数字，一般/文本格式改为两位小数。
    - 空白：保持空白。
    - 其他无法转换的值：保留原值，计入 invalid_cells 并记录坐标。
    """
    raw = cell.value
    if _is_blank(raw):
        return None

    if cell.data_type == "f":
        result.formula_cells += 1
        number = _to_number(formula_reader.value(cell.row, cell.column))
        if number is None:
            result.formula_missing += 1
            if len(result._formula_missing_samples) < 10:
                result._formula_missing_samples.append(cell.coordinate)
            return None
        cell.value = number
        if str(cell.number_format).strip() in ("General", "@"):
            cell.number_format = "0.00"
        result.numeric_cells += 1
        result.converted_cells += 1
        return number

    number = _to_number(raw)
    if number is None:
        result.invalid_cells += 1
        if len(result._invalid_samples) < 10:
            result._invalid_samples.append(cell.coordinate)
        return None

    changed = not isinstance(raw, float) or not math.isfinite(raw)
    if changed:
        cell.value = number
        if isinstance(raw, str) and str(cell.number_format).strip() in ("General", "@"):
            cell.number_format = "0.00"
        result.converted_cells += 1
    result.numeric_cells += 1
    return number


# ---------------------------------------------------------------------------
# 筛选 / 数据验证 / 条件格式 / 合并区域辅助
# ---------------------------------------------------------------------------
def _clear_filters(ws: Worksheet, start_row: int = DATA_START_ROW) -> None:
    """
    清除工作表的筛选状态并取消隐藏被筛选掉的行。

    openpyxl 没有 Excel UI 意义上的筛选 API，本程序用 Python 条件判断
    完成筛选/删除；真正的 Excel 筛选只可能来自源文件，因此这里把源文件
    遗留的 AutoFilter 条件和隐藏行全部清除，恢复全量数据。
    """
    try:
        auto_filter = ws.auto_filter
        if auto_filter is not None:
            if auto_filter.filterColumn:
                auto_filter.filterColumn = []
            if getattr(auto_filter, "sortState", None) is not None:
                auto_filter.sortState = None
    except Exception:
        pass

    try:
        for row_index, dimension in ws.row_dimensions.items():
            if row_index >= start_row and dimension.hidden:
                dimension.hidden = False
    except Exception:
        pass


def _remap_row_span(
    min_row: int,
    max_row: int,
    deleted_sorted: Sequence[int],
    deleted_set: set,
) -> Optional[Tuple[int, int]]:
    """
    计算原行区间在删除若干整行后的新行区间。

    若整个区间都被删除，返回 None。只处理连续区间；删除行后剩余行
    在 Excel 中自然接续，所以仍是连续的。
    """
    if max_row < min_row:
        return None
    deleted_count = bisect_right(deleted_sorted, max_row) - bisect_right(
        deleted_sorted, min_row - 1
    )
    span_length = max_row - min_row + 1
    if deleted_count >= span_length:
        return None

    first = min_row
    while first in deleted_set:
        first += 1
    last = max_row
    while last in deleted_set:
        last -= 1

    # 注意：即使本区间内没有删除行，只要前面有删行，区间也必须整体上移。
    # 例如逐行创建的下拉菜单 L142 在删掉 10 行后应变成 L132，而不是保持 L142。
    new_first = first - bisect_right(deleted_sorted, first)
    new_last = last - bisect_right(deleted_sorted, last)
    if new_first > new_last:
        return None
    return new_first, new_last


def _range_ref(min_col: int, min_row: int, max_col: int, max_row: int) -> str:
    return (
        f"{get_column_letter(min_col)}{min_row}:"
        f"{get_column_letter(max_col)}{max_row}"
    )


def _remap_data_validations(
    ws: Worksheet, deleted_sorted: Sequence[int], deleted_set: set
) -> bool:
    """删除行后同步移动 L 列等数据验证（下拉菜单）的范围。"""
    try:
        container = ws.data_validations
        if container is None:
            return True

        pending = []
        for validation in list(container.dataValidation):
            new_ranges = []
            for cell_range in list(validation.sqref.ranges):
                span = _remap_row_span(
                    cell_range.min_row,
                    cell_range.max_row,
                    deleted_sorted,
                    deleted_set,
                )
                if span is None:
                    continue
                new_ranges.append(
                    CellRange(
                        min_col=cell_range.min_col,
                        min_row=span[0],
                        max_col=cell_range.max_col,
                        max_row=span[1],
                    )
                )
            if new_ranges:
                pending.append(
                    (validation, " ".join(r.coord for r in new_ranges))
                )

        kept = []
        for validation, sqref in pending:
            validation.sqref = sqref
            kept.append(validation)
        container.dataValidation = kept
        return True
    except Exception:
        return False


def _remap_auto_filter(
    ws: Worksheet, deleted_sorted: Sequence[int], deleted_set: set
) -> bool:
    """删除行后缩小/移动 AutoFilter 范围，并取消筛选条件。"""
    try:
        auto_filter = ws.auto_filter
        if auto_filter is None:
            return True

        if auto_filter.ref:
            bounds = range_boundaries(auto_filter.ref)
            if bounds:
                min_col, min_row, max_col, max_row = bounds
                span = _remap_row_span(
                    min_row, max_row, deleted_sorted, deleted_set
                )
                if span is None:
                    auto_filter.ref = None
                else:
                    auto_filter.ref = _range_ref(
                        min_col, span[0], max_col, span[1]
                    )

        auto_filter.filterColumn = []
        auto_filter.sortState = None
        return True
    except Exception:
        return False


def _remap_conditional_formatting(
    ws: Worksheet, deleted_sorted: Sequence[int], deleted_set: set
) -> bool:
    """
    同步移动条件格式范围。

    ConditionalFormatting 对象以 sqref 参与哈希，不能原地改完仍放在原
    字典里；这里按 openpyxl 3.1 的内部结构重建一个 OrderedDict。
    """
    try:
        cf_list = ws.conditional_formatting
        if not cf_list:
            return True

        entries = []
        for conditional_format, rules in list(cf_list._cf_rules.items()):
            new_ranges = []
            for cell_range in list(conditional_format.sqref.ranges):
                span = _remap_row_span(
                    cell_range.min_row,
                    cell_range.max_row,
                    deleted_sorted,
                    deleted_set,
                )
                if span is None:
                    continue
                new_ranges.append(
                    CellRange(
                        min_col=cell_range.min_col,
                        min_row=span[0],
                        max_col=cell_range.max_col,
                        max_row=span[1],
                    )
                )
            if new_ranges:
                entries.append(
                    (
                        " ".join(r.coord for r in new_ranges),
                        rules,
                        conditional_format.pivot,
                    )
                )

        rebuilt = OrderedDict()
        for sqref, rules, pivot in entries:
            new_cf = ConditionalFormatting(sqref=sqref, pivot=pivot)
            new_cf.rules = rules
            rebuilt[new_cf] = rules
        cf_list._cf_rules = rebuilt
        return True
    except Exception:
        return False


def _remap_tables(
    ws: Worksheet, deleted_sorted: Sequence[int], deleted_set: set
) -> bool:
    """删除行后同步 Excel 表格对象（Table）的引用范围。"""
    try:
        if not ws.tables:
            return True

        for table in list(ws.tables.values()):
            bounds = range_boundaries(table.ref)
            if not bounds:
                continue
            min_col, min_row, max_col, max_row = bounds
            span = _remap_row_span(min_row, max_row, deleted_sorted, deleted_set)
            if span is None:
                continue
            table.ref = _range_ref(min_col, span[0], max_col, span[1])

            table_filter = getattr(table, "autoFilter", None)
            if table_filter is not None and table_filter.ref:
                table_bounds = range_boundaries(table_filter.ref)
                if table_bounds:
                    t_min_col, t_min_row, t_max_col, t_max_row = table_bounds
                    t_span = _remap_row_span(
                        t_min_row, t_max_row, deleted_sorted, deleted_set
                    )
                    if t_span is not None:
                        table_filter.ref = _range_ref(
                            t_min_col, t_span[0], t_max_col, t_span[1]
                        )
        return True
    except Exception:
        return False


def _delete_contiguous_rows(
    ws: Worksheet,
    row_numbers: Sequence[int],
    stop_event: StopEvent = None,
    progress: Optional[ProgressCallback] = None,
    data_start_row: int = DATA_START_ROW,
) -> None:
    """
    批量删除整行：一次压实，避免逐行调用 delete_rows。

    这是处理超大表格的关键优化。openpyxl 的 ws.delete_rows() 每次都会把
    下方所有单元格上移；如果删除 1000+ 个不连续行，就会变成 O(n²)，
    31k 行的表可能卡住一两分钟。这里改为：
      1. 只遍历一次原数据区；
      2. 把保留下来的单元格对象直接搬到目标行（保留样式、批注、超链接）；
      3. 最后统一清理尾部多余单元格和行高。

    逻辑上仍然是“从后往前删除”的等价结果，但删除动作只发生在一次
    内存压实中。每个 1000 行检查一次停止标志，避免用户中止后继续跑。
    """
    if not row_numbers:
        return

    start = max(1, int(data_start_row))
    ordered = sorted(set(row_numbers))
    deleted_set = set(ordered)
    max_row = ws.max_row
    if max_row < start:
        return

    total_rows = max_row - start + 1
    logger.info(
        "倒序删除行：开始批量压实，共删除 %d 行（原数据区 %d 行）",
        len(ordered),
        total_rows,
    )
    _emit(progress, 60, f"正在批量删除 {len(ordered)} 行…")

    max_col = ws.max_column
    target = start
    processed = 0
    for source in range(start, max_row + 1):
        if source in deleted_set:
            continue

        if target != source:
            # 目标行可能是刚被删除的行，先清掉它的旧单元格和旧行高。
            for col in range(1, max_col + 1):
                ws._cells.pop((target, col), None)

            old_dimension = ws.row_dimensions.pop(source, None)
            ws.row_dimensions.pop(target, None)
            if old_dimension is not None:
                old_dimension.index = target
                ws.row_dimensions[target] = old_dimension

            # 直接搬移 Cell 对象，避免重新创建样式和丢失超链接/批注。
            for col in range(1, max_col + 1):
                cell = ws._cells.pop((source, col), None)
                if cell is not None:
                    cell.row = target
                    ws._cells[(target, col)] = cell

        target += 1
        processed += 1
        if processed % 1000 == 0:
            _check_stop(stop_event)
            logger.info(
                "倒序删除行：已压实 %d/%d 行（诊断检查点）",
                processed,
                total_rows,
            )
            _emit(
                progress,
                60 + min(4, int(4 * processed / max(1, total_rows))),
                f"正在清理已删除行，已处理 {processed}/{total_rows} 行…",
            )

    # 删除尾部残留：这些是已删除行或已搬到前面的旧行。
    for key in [key for key in ws._cells if key[0] >= target]:
        del ws._cells[key]
    for row_index in [row_index for row_index in ws.row_dimensions if row_index >= target]:
        ws.row_dimensions.pop(row_index, None)

    ws._current_row = max(start - 1, target - 1)
    _check_stop(stop_event)



def _has_data_area_merges(ws: Worksheet, data_start_row: int = DATA_START_ROW) -> bool:
    """数据区（指定起始行起）是否存在合并单元格。"""
    for merged in ws.merged_cells.ranges:
        if merged.max_row >= data_start_row:
            return True
    return False


def _l_dropdown_exists(ws: Worksheet, col_l: int) -> bool:
    try:
        for validation in ws.data_validations.dataValidation:
            for cell_range in validation.sqref.ranges:
                if cell_range.min_col <= col_l <= cell_range.max_col:
                    return True
    except Exception:
        pass
    return False


def _l_dropdown_covers(
    ws: Worksheet, col_l: int, data_rows: Sequence[int]
) -> bool:
    """
    判断 L 列下拉菜单是否覆盖全部数据行。

    有些表格（尤其是 WPS 生成的文件）不会使用一个 L3:L30000 的大范围，
    而是给每个 L 单元格分别添加 DataValidation。此时不能仅凭“是否存在某个
    单独范围覆盖全部行”来判断，而要把所有覆盖 L 列的验证区间合并后，
    检查合并区间是否连续覆盖数据行范围。
    """
    if not data_rows:
        return True
    required_min = min(data_rows)
    required_max = max(data_rows)

    intervals: List[Tuple[int, int]] = []
    try:
        for validation in ws.data_validations.dataValidation:
            for cell_range in validation.sqref.ranges:
                # 只收集确实覆盖 L 列、且与数据区有交集的验证范围。
                if cell_range.min_col <= col_l <= cell_range.max_col:
                    start = max(cell_range.min_row, required_min)
                    end = min(cell_range.max_row, required_max)
                    if start <= end:
                        intervals.append((start, end))
    except Exception:
        return False

    if not intervals:
        return False

    # 合并区间，并检查从 required_min 到 required_max 是否存在空洞。
    intervals.sort()
    covered_until = required_min - 1
    for start, end in intervals:
        if start > covered_until + 1:
            return False
        if end > covered_until:
            covered_until = end
        if covered_until >= required_max:
            return True
    return covered_until >= required_max


def _new_l_cell_with_donor_style(ws: Worksheet, row: int, col_l: int):
    """创建缺失的 L 单元格，并尽量复制上/下一行的样式。"""
    cell = ws.cell(row=row, column=col_l)
    for delta in (1, -1, 2, -2):
        donor = _cell_at(ws, row + delta, col_l)
        if donor is not None and donor.has_style:
            cell._style = copy(donor._style)
            break
    return cell


def _set_accept_many(ws: Worksheet, rows: Sequence[int], col_l: int) -> int:
    """
    批量写入 Accept。

    先直接查 openpyxl 的 _cells 字典，避免每行都走 ws.cell(row, col)
    的创建/查找流程；只有模板里不存在的 L 单元格才创建并复制样式。
    返回实际写入（值发生改变）的单元格数。
    """
    if not rows:
        return 0

    direct_cells = getattr(ws, "_cells", None)
    written = 0
    for row in rows:
        cell = None
        if isinstance(direct_cells, dict):
            cell = direct_cells.get((row, col_l))
        if cell is None:
            cell = _new_l_cell_with_donor_style(ws, row, col_l)
        if cell.value != ACCEPT:
            cell.value = ACCEPT
            written += 1
    return written


def ensure_output_writable(target: Path) -> None:
    """
    导出前权限预检查（不要求管理员权限）。

    os.access 只是快速判断，真正可靠的是在目标文件夹里创建并写一个
    临时探针文件；Windows 的 ACL、只读目录和文件占用都能在这里提前发现。
    """
    target = Path(target)
    parent = target.parent

    if not parent.exists():
        raise CleanerError(f"导出文件夹不存在：{parent}")
    if not parent.is_dir():
        raise CleanerError(f"导出位置不是文件夹：{parent}")
    if not os.access(parent, os.W_OK):
        raise CleanerError(PERMISSION_MESSAGE)

    if target.exists():
        if target.is_dir():
            raise CleanerError("导出路径是一个文件夹，请选择具体的 .xlsx 文件名。")
        if not os.access(target, os.W_OK):
            raise CleanerError(
                "目标文件是只读的，请取消只读属性，或换一个导出文件名。"
            )
        try:
            # 不截断文件，只验证当前进程能否打开它写入。
            with open(target, "r+b"):
                pass
        except PermissionError as exc:
            raise CleanerError(
                "目标文件正在被 Excel/WPS 占用，或当前账户没有写入权限。"
                "请关闭文件后重试，或更换导出位置。"
            ) from exc
        except OSError as exc:
            raise CleanerError(f"无法检查目标文件是否可写：{exc}") from exc

    probe: Optional[Path] = None
    try:
        descriptor, probe_name = tempfile.mkstemp(
            prefix=".excel-cleaner-perm-",
            suffix=".tmp",
            dir=str(parent),
        )
        os.close(descriptor)
        probe = Path(probe_name)
        with open(probe, "wb") as stream:
            stream.write(b"excel-cleaner-write-test")
        probe.unlink()
        probe = None
    except PermissionError as exc:
        raise CleanerError(PERMISSION_MESSAGE) from exc
    except OSError as exc:
        raise CleanerError(f"目标文件夹不可写：{exc}") from exc
    finally:
        if probe is not None:
            try:
                probe.unlink(missing_ok=True)
            except OSError:
                pass


def _select_target_sheet(ws_all: Sequence[Worksheet]) -> Tuple[Worksheet, int, List[str]]:
    warnings: List[str] = []
    if len(ws_all) >= TARGET_SHEET_POSITION:
        worksheet = ws_all[TARGET_SHEET_POSITION - 1]
        if worksheet.title.strip().casefold() != TARGET_SHEET_NAME.casefold():
            warnings.append(
                f"第 3 个工作表名称为“{worksheet.title}”，已按要求处理第 3 个表。"
            )
        return worksheet, TARGET_SHEET_POSITION, warnings

    for index, worksheet in enumerate(ws_all, start=1):
        if worksheet.title.strip().casefold() == TARGET_SHEET_NAME.casefold():
            warnings.append(
                f"工作簿不足 3 个工作表，已回退处理名为“{worksheet.title}”的工作表。"
            )
            return worksheet, index, warnings

    raise CleanerError(
        f"未找到第 {TARGET_SHEET_POSITION} 个工作表（{TARGET_SHEET_NAME}）。"
        f"当前工作簿只有 {len(ws_all)} 个工作表。"
    )


# ---------------------------------------------------------------------------
# 清洗流程
# ---------------------------------------------------------------------------
def _convert_prices(
    ws: Worksheet,
    data_rows: Sequence[int],
    result: CleanResult,
    formula_reader: _FormulaValueReader,
    layout: HeaderLayout,
    progress: Optional[ProgressCallback],
    stop_event: StopEvent,
) -> None:
    """步骤 1：把当前基础价格、推荐基础价格两列转换为数字。"""
    _check_stop(stop_event)
    _emit(
        progress,
        8,
        f"步骤 1/4：正在将 {layout.col_i_letter}/{layout.col_j_letter} 列转为数字"
        f"（{len(data_rows)} 行）…",
    )

    price_cells = [
        (row, column, cell)
        for row in data_rows
        for column in (layout.col_i, layout.col_j)
        if (cell := _cell_at(ws, row, column)) is not None
    ]
    total_cells = max(1, len(price_cells))
    cell_step = max(1, total_cells // 30)

    for index, (_row, _column, cell) in enumerate(price_cells, start=1):
        if index % 100 == 0:
            _check_stop(stop_event)
        if index % 1000 == 0:
            logger.info(
                "步骤 1：已转换 %d/%d 个价格单元格（诊断检查点）",
                index,
                total_cells,
            )
        _convert_price_cell(cell, formula_reader, result)
        if index % cell_step == 0 or index == total_cells:
            _emit(
                progress,
                8 + int(24 * index / total_cells),
                f"步骤 1/4：已转换 {index}/{total_cells} 个价格单元格…",
            )

    _check_stop(stop_event)
    _emit(
        progress,
        33,
        f"步骤 1/4 完成：数字 {result.numeric_cells} 个，实际转换 "
        f"{result.converted_cells} 个，无法转换 {result.invalid_cells} 个"
        + (
            f"，公式缺少缓存 {result.formula_missing} 个。"
            if result.formula_missing
            else "。"
        ),
    )


def _delete_rows_by_rules(
    ws: Worksheet,
    data_rows: Sequence[int],
    result: CleanResult,
    formula_reader: _FormulaValueReader,
    layout: HeaderLayout,
    config: ResolvedCleanerConfig,
    progress: Optional[ProgressCallback],
    stop_event: StopEvent,
) -> None:
    """步骤 2/3：按供货价+活动价、低价两条规则删除整行。"""
    _check_stop(stop_event)
    total = max(1, len(data_rows))
    step = max(1, total // 30)

    logger.info(
        "开始筛选删除 | 供货价=%s | 活动价=%s | 低价=%s | 列=%s/%s/%s",
        config.supply_price,
        config.activity_price,
        config.low_price,
        layout.col_i_letter,
        layout.col_j_letter,
        layout.col_l_letter,
    )
    _emit(
        progress,
        35,
        f"步骤 2/4：筛选 当前基础价格 = 供货价 {config.supply_price:g} 且 "
        f"推荐基础价格 < 活动价 {config.activity_price:g} 的行；"
        f"步骤 3/4：筛选 推荐基础价格 ≤ 低价 {config.low_price:g} 的行…",
    )
    # 开始前清除源文件遗留的筛选，确保全量数据参与判断。
    _clear_filters(ws, layout.data_start_row)

    condition_rows: List[int] = []
    condition_set: set = set()
    low_rows_all: List[int] = []
    for index, row in enumerate(data_rows, start=1):
        if index % 100 == 0:
            _check_stop(stop_event)
        if index % 1000 == 0:
            logger.info(
                "筛选删除：已检查 %d/%d 行，规则一命中 %d 行，低价命中 %d 行"
                "（诊断检查点）",
                index,
                total,
                len(condition_rows),
                len(low_rows_all),
            )

        i_value = _read_filter_number(
            ws,
            row,
            layout.col_i,
            formula_reader,
            result,
            count_missing=False,
        )
        j_value = _read_filter_number(
            ws,
            row,
            layout.col_j,
            formula_reader,
            result,
            count_missing=False,
        )

        # 规则一：I = 供货价 且 J < 活动价。
        if (
            i_value is not None
            and j_value is not None
            and math.isclose(
                i_value,
                config.supply_price,
                rel_tol=I_COMPARE_TOLERANCE,
                abs_tol=I_COMPARE_TOLERANCE,
            )
            and j_value < config.activity_price
        ):
            condition_rows.append(row)
            condition_set.add(row)

        # 规则二：J <= 低价（在规则一删除后的剩余行中统计）。
        if j_value is not None and j_value <= config.low_price:
            low_rows_all.append(row)

        if index % step == 0 or index == total:
            _emit(
                progress,
                35 + int(18 * index / total),
                f"步骤 2/3：已检查 {index}/{total} 行…",
            )

    low_only = [row for row in low_rows_all if row not in condition_set]
    to_delete = sorted(condition_rows + low_only)
    result.deleted_condition_rows = len(condition_rows)
    result.deleted_low_price_rows = len(low_only)
    result.deleted_rows = len(to_delete)

    _check_stop(stop_event)
    logger.info(
        "筛选删除命中：规则一 %d 行，规则二（剩余行中）%d 行，合计 %d 行",
        result.deleted_condition_rows,
        result.deleted_low_price_rows,
        result.deleted_rows,
    )
    _emit(
        progress,
        54,
        f"步骤 2/4：命中 {result.deleted_condition_rows} 行；"
        f"步骤 3/4：剩余行中命中 {result.deleted_low_price_rows} 行；"
        f"合计删除 {result.deleted_rows} 行…",
    )

    if to_delete:
        if _has_data_area_merges(ws, layout.data_start_row):
            raise CleanerError(
                f"工作表“{ws.title}”的数据区存在合并单元格，无法安全执行整行删除。"
                "请先在 Excel/WPS 中取消数据区的合并单元格，再重新导入。"
            )

        # 安全保护：Table 带汇总行时，行删除可能破坏汇总结构。
        try:
            for table in ws.tables.values():
                if getattr(table, "totalsRowCount", 0):
                    result.warnings.append(
                        "检测到 Excel 表格（Table）含汇总行，删除行后请检查表格汇总范围。"
                    )
                    break
        except Exception:
            pass

        _delete_contiguous_rows(
            ws,
            to_delete,
            stop_event,
            progress,
            data_start_row=layout.data_start_row,
        )
        _check_stop(stop_event)

        # openpyxl 的 delete_rows 只移动单元格，不更新下拉菜单、条件格式
        # 和 AutoFilter 的范围，这里手动同步，确保操作列下拉菜单仍覆盖数据行。
        if not _remap_data_validations(ws, to_delete, set(to_delete)):
            result.warnings.append(
                "删除行后未能自动调整数据验证（下拉菜单）范围，"
                f"请在 Excel 中检查 {layout.col_l_letter} 列下拉。"
            )
        if not _remap_conditional_formatting(ws, to_delete, set(to_delete)):
            result.warnings.append(
                "删除行后未能自动调整条件格式范围，请在 Excel 中检查条件格式。"
            )
        if not _remap_auto_filter(ws, to_delete, set(to_delete)):
            result.warnings.append(
                "删除行后未能自动调整筛选范围，已尽量清除筛选条件。"
            )
        if not _remap_tables(ws, to_delete, set(to_delete)):
            result.warnings.append(
                "删除行后未能自动调整 Excel 表格（Table）范围，请打开文件后检查。"
            )
    else:
        _emit(progress, 60, "步骤 2/3：没有需要删除的行。")

    _emit(progress, 66, "步骤 4/4：清除所有筛选状态，恢复全量数据…")
    _clear_filters(ws, layout.data_start_row)
    _emit(
        progress,
        68,
        f"步骤 2/4 和 3/4 完成：按供货价/活动价删除 "
        f"{result.deleted_condition_rows} 行；按低价规则删除 "
        f"{result.deleted_low_price_rows} 行；合计 {result.deleted_rows} 行。",
    )


def _fill_accept(
    ws: Worksheet,
    result: CleanResult,
    layout: HeaderLayout,
    progress: Optional[ProgressCallback],
    stop_event: StopEvent,
) -> None:
    """步骤 4：剩余所有行的 Action 都写成 Accept（覆盖原值）。"""
    _check_stop(stop_event)
    remaining_rows = _collect_data_rows(ws, layout.data_start_row)
    result.accept_rows = len(remaining_rows)
    result.data_rows_after = len(remaining_rows)
    _emit(
        progress,
        72,
        f"步骤 4/4：正在将剩余 {len(remaining_rows)} 行的 "
        f"{layout.col_l_letter} 列 Action 全部写成 Accept…",
    )
    result.accept_written = _set_accept_many(
        ws, remaining_rows, layout.col_l
    )
    _check_stop(stop_event)
    _emit(progress, 84, "步骤 4/4：清除所有筛选状态…")
    _clear_filters(ws, layout.data_start_row)
    _emit(
        progress,
        86,
        f"步骤 4/4 完成：{result.accept_rows} 行均为 Accept"
        f"（其中 {result.accept_written} 个单元格发生改变）。",
    )


# ---------------------------------------------------------------------------
# 对外入口
# ---------------------------------------------------------------------------
def process_workbook(
    input_path: str | os.PathLike,
    output_path: str | os.PathLike,
    progress: Optional[ProgressCallback] = None,
    config: Optional[CleanerConfig] = None,
    stop_event: StopEvent = None,
) -> CleanResult:
    """
    执行完整清洗并另存为 output_path。

    参数：
        input_path  : 源 .xlsx 文件
        output_path : 导出 .xlsx 文件（可与源文件相同，此时安全覆盖）
        progress    : 可选回调 (percent, message)，在 GUI 线程外调用
        config      : 可选的三参数配置；默认 供货价 11、活动价 3.2、低价 3.0
        stop_event  : 可选的 threading.Event；置位后尽快中止且绝不保存

    返回：
        CleanResult 统计信息

    异常：
        ProcessInterruptedError：用户主动中止，未保存任何文件；
        CleanerError：其他中文可读错误；其他异常会包装为 CleanerError。
    """
    started = time.perf_counter()
    source = Path(input_path).expanduser()
    target = Path(output_path).expanduser()
    resolved = (config or CleanerConfig()).resolve()
    logger.info("=" * 60)
    logger.info(
        "开始处理工作簿 | input=%s | output=%s | config=%s",
        source,
        target,
        resolved,
    )

    _check_stop(stop_event)
    if not source.exists() or not source.is_file():
        raise CleanerError(f"源文件不存在：{source}")
    if source.suffix.lower() != ".xlsx":
        raise CleanerError("仅支持 .xlsx 格式的 Excel 工作簿。")
    try:
        if source.stat().st_size == 0:
            raise CleanerError("源文件为空，无法处理。")
    except OSError as exc:
        raise CleanerError(f"无法读取源文件信息：{exc}") from exc

    if target.suffix.lower() != ".xlsx":
        raise CleanerError("导出文件必须使用 .xlsx 扩展名。")
    if target.exists() and target.is_dir():
        raise CleanerError("导出路径是一个文件夹，请选择具体的 .xlsx 文件名。")
    if not target.parent.exists():
        raise CleanerError(f"导出文件夹不存在：{target.parent}")

    # 权限预检查：在真正读取/处理大文件之前就发现问题，避免用户等了
    # 很久才在保存阶段失败；也不要求管理员权限，只检查当前账户能否写。
    ensure_output_writable(target)

    _emit(progress, 2, "正在读取工作簿…")

    workbook = None
    formula_reader: Optional[_FormulaValueReader] = None
    temp_path: Optional[Path] = None

    try:
        try:
            workbook = load_workbook(
                filename=str(source), data_only=False, read_only=False
            )
        except PermissionError as exc:
            raise CleanerError(
                "无法读取源文件。文件可能正在被 Excel/WPS 占用，"
                "请关闭文件后重试。"
            ) from exc
        except (BadZipFile, InvalidFileException, KeyError) as exc:
            raise CleanerError(
                "文件不是有效的 .xlsx 工作簿（可能已损坏，或实际是 .xls 文件）。"
            ) from exc
        except OSError as exc:
            raise CleanerError(f"读取工作簿失败：{exc}") from exc

        if not workbook.worksheets:
            raise CleanerError("工作簿中没有任何工作表。")

        worksheet, sheet_position, selection_warnings = _select_target_sheet(
            workbook.worksheets
        )
        result = CleanResult(
            input_path=source,
            output_path=target,
            sheet_name=worksheet.title,
            sheet_position=sheet_position,
            data_rows_before=0,
            warnings=list(selection_warnings),
        )

        _emit(progress, 5, f"目标工作表：第 {sheet_position} 个 · {worksheet.title}")
        layout = locate_header_layout(worksheet)
        result.header_row = layout.header_row
        result.description_row = layout.description_row
        result.data_start_row = layout.data_start_row
        result.col_i_letter = layout.col_i_letter
        result.col_j_letter = layout.col_j_letter
        result.col_l_letter = layout.col_l_letter
        logger.info(
            "表头定位成功 | 表头第 %d 行 | 说明第 %d 行 | 数据第 %d 行起 | "
            "当前基础价格=%s | 推荐基础价格=%s | Action=%s",
            layout.header_row,
            layout.description_row,
            layout.data_start_row,
            layout.col_i_letter,
            layout.col_j_letter,
            layout.col_l_letter,
        )
        _emit(
            progress,
            6,
            f"已定位表头：第 {layout.header_row} 行；价格列 "
            f"{layout.col_i_letter}/{layout.col_j_letter}，"
            f"动作列 {layout.col_l_letter}；数据从第 {layout.data_start_row} 行起。",
        )
        data_rows = _collect_data_rows(worksheet, layout.data_start_row)
        if not data_rows:
            raise CleanerError(
                f"工作表“{worksheet.title}”表头（第 {layout.header_row} 行）与说明行"
                f"（第 {layout.description_row} 行）之后没有可处理的数据。"
            )
        result.data_rows_before = len(data_rows)

        if not _l_dropdown_exists(worksheet, layout.col_l):
            result.warnings.append(
                f"未在 {layout.col_l_letter} 列检测到数据验证（下拉菜单）；"
                "已保留源文件的其他格式，请确认模板是否本来没有下拉。"
            )

        formula_reader = _FormulaValueReader(
            source, sheet_position, worksheet.title
        )

        # ---------------- 步骤 1：价格转数字 ----------------
        _convert_prices(
            worksheet,
            data_rows,
            result,
            formula_reader,
            layout,
            progress,
            stop_event,
        )

        if result.invalid_cells:
            sample = "、".join(result._invalid_samples)
            suffix = " 等" if result.invalid_cells > len(result._invalid_samples) else ""
            result.warnings.append(
                f"{layout.col_i_letter}/{layout.col_j_letter} 列有 "
                f"{result.invalid_cells} 个值无法转换为数字，已保留原值并跳过"
                f"筛选判断（{sample}{suffix}）。"
            )
        if result.formula_cells:
            message = (
                f"{layout.col_i_letter}/{layout.col_j_letter} 列有 "
                f"{result.formula_cells} 个公式单元格，已按 Excel 缓存结果转换为数字"
                "（输出文件不再保留这些公式）"
            )
            if result.formula_missing:
                sample = "、".join(result._formula_missing_samples)
                suffix = (
                    " 等"
                    if result.formula_missing > len(result._formula_missing_samples)
                    else ""
                )
                message += (
                    f"；其中 {result.formula_missing} 个读取不到缓存值，"
                    f"已保留原公式并跳过筛选判断（{sample}{suffix}）。"
                    "请先在 Excel/WPS 中打开并保存一次后再处理"
                )
            result.warnings.append(message + "。")

        # ---------------- 步骤 2/3：按规则删除行 ----------------
        _delete_rows_by_rules(
            worksheet,
            data_rows,
            result,
            formula_reader,
            layout,
            resolved,
            progress,
            stop_event,
        )

        # ---------------- 步骤 4：全部写入 Accept ----------------
        _fill_accept(worksheet, result, layout, progress, stop_event)

        if result.data_rows_before and not result.data_rows_after:
            result.warnings.append("所有数据行均已被删除，导出文件只剩表头/说明行。")
        if (
            result.deleted_rows
            and _l_dropdown_exists(worksheet, layout.col_l)
            and not _l_dropdown_covers(
                worksheet,
                layout.col_l,
                _collect_data_rows(worksheet, layout.data_start_row),
            )
        ):
            result.warnings.append(
                f"{layout.col_l_letter} 列下拉菜单范围可能未覆盖全部数据行，"
                "请在 Excel 中检查。"
            )

        # 让导出文件打开时定位到被处理的第 3 个工作表。
        try:
            workbook.active = sheet_position - 1
        except Exception:
            pass

        _check_stop(stop_event)
        # 保存前再检查一次权限，防止处理期间目录权限发生变化。
        ensure_output_writable(target)
        _emit(progress, 88, "正在保存导出文件…")

        # 先写临时文件再原子替换，避免保存失败或文件被占用时破坏原文件。
        try:
            file_descriptor, temp_name = tempfile.mkstemp(
                prefix=".excel-cleaner-",
                suffix=".tmp.xlsx",
                dir=str(target.parent),
            )
            os.close(file_descriptor)
            temp_path = Path(temp_name)

            _check_stop(stop_event)
            workbook.save(str(temp_path))
            if not temp_path.exists() or temp_path.stat().st_size == 0:
                raise OSError("写入临时文件失败。")

            _check_stop(stop_event)
            os.replace(str(temp_path), str(target))
            temp_path = None
        except PermissionError as exc:
            raise CleanerError(
                "无法写入导出文件。目标文件夹没有写入权限，请更换导出位置"
                "（建议保存到桌面或 D 盘）；如果目标文件正在 Excel/WPS "
                "中打开，请关闭后重试。"
            ) from exc
        except OSError as exc:
            raise CleanerError(f"保存导出文件失败：{exc}") from exc

        result.data_rows_after = len(
            _collect_data_rows(worksheet, layout.data_start_row)
        )
        result.elapsed_seconds = time.perf_counter() - started
        _emit(progress, 100, "处理完成，文件已导出。")
        return result

    except CleanerError:
        raise
    except Exception as exc:
        raise CleanerError(f"处理过程中发生错误：{exc}") from exc
    finally:
        if temp_path is not None:
            try:
                temp_path.unlink(missing_ok=True)
            except OSError:
                pass
        if formula_reader is not None:
            formula_reader.close()
        if workbook is not None:
            try:
                workbook.close()
            except Exception:
                pass
