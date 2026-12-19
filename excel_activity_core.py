# -*- coding: utf-8 -*-
"""
活动助手核心逻辑（与图形界面分离）。

规则（全部以“活动模板”第三个工作表为准）：
  1. C 列 Activity base price-USD 文本转数字；
  2. C >= 阈值（默认 3.2）的行，把 C 改成替换值（默认 3.2）；
  3. C < 阈值（默认 3.2）的行，整行删除；
  4. D 列 Activity quantity 所有数据行的数值统一改为 3000；
  5. 空值/非数字 C 保留原值，不报警（按业务要求）。

数据从第 3 行开始，第 1 行是字段名，第 2 行是说明。
删除行使用一次内存压实，不做逐行 delete_rows，避免大表卡死。
D/F 两列在原模板里存在纵向合并单元格，只有左上角有值。Temu 上传时
要求每一行都有完整字段，否则会提示 Required information missing；
因此本模块会在删除行前把数据区合并区域展平，把锚点值复制到每一行，
再执行行删除。表头区域的合并保持不动。

为了尽量保留原表格式，本模块复用 excel_cleaner_core 中已经验证过的
数据验证、条件格式、AutoFilter、Table 重映射函数。
"""

from __future__ import annotations

import logging
import os
import re
import tempfile
import time
from bisect import bisect_right
from copy import copy
from dataclasses import dataclass
from pathlib import Path
from typing import Callable, List, Optional, Sequence, Tuple

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from excel_cleaner_core import (
    CleanerError,
    DATA_START_ROW,
    ProcessInterruptedError,
    _cell_at,
    _check_stop,
    _clear_filters,
    _collect_data_rows,
    _delete_contiguous_rows,
    _emit,
    _finite_number,
    _parse_column_letter,
    _remap_auto_filter,
    _remap_conditional_formatting,
    _remap_data_validations,
    _remap_tables,
    _select_target_sheet,
    _is_blank,
    _to_number,
    ensure_output_writable,
)

logger = logging.getLogger("excel_cleaner.activity")

ACTIVITY_HEADER_C = "Activity base price-USD"
ACTIVITY_HEADER_D = "Activity quantity"
DEFAULT_D_VALUE = 3000.0
ACTIVITY_MAX_ROWS = 3000
_TEMPLATE_PREFIX_RE = re.compile(r"Template_\d+", re.IGNORECASE)


def simplify_activity_stem(stem: str) -> str:
    """删除“Template_数字”及其前缀，只保留活动/批次等可读后缀。"""
    match = _TEMPLATE_PREFIX_RE.search(stem)
    if match:
        stem = stem[match.end() :]
    stem = stem.lstrip("_- ")
    return stem or "activity"


def activity_output_stem(input_path: Path) -> str:
    """活动助手输出文件的基础名（不含 _cleaned 后缀）。"""
    return simplify_activity_stem(Path(input_path).stem)


class ActivityError(CleanerError):
    """活动助手清洗失败。"""


class ActivityHeaderError(ActivityError):
    """活动模板的 C/D 列表头不符合要求。"""


@dataclass(frozen=True)
class ActivityConfig:
    """界面可配置的活动助手参数。"""

    col_c: str = "C"
    col_d: str = "D"
    c_threshold: float = 3.2
    c_replacement: float = 3.2
    d_value: float = DEFAULT_D_VALUE

    def resolve(self) -> "ResolvedActivityConfig":
        c_index, c_letter = _parse_column_letter(self.col_c, "C 列字母")
        d_index, d_letter = _parse_column_letter(self.col_d, "D 列字母")
        if c_index == d_index:
            raise ActivityError("C 列和 D 列不能是同一列。")

        return ResolvedActivityConfig(
            col_c_letter=c_letter,
            col_c_index=c_index,
            col_d_letter=d_letter,
            col_d_index=d_index,
            c_threshold=_finite_number(self.c_threshold, "C 列阈值"),
            c_replacement=_finite_number(self.c_replacement, "C 列替换值"),
            d_value=_finite_number(self.d_value, "D 列数值"),
        )


@dataclass(frozen=True)
class ResolvedActivityConfig:
    col_c_letter: str
    col_c_index: int
    col_d_letter: str
    col_d_index: int
    c_threshold: float
    c_replacement: float
    d_value: float


@dataclass
class ActivityResult:
    input_path: Path
    output_path: Path
    sheet_name: str
    sheet_index: int
    data_rows_before: int
    data_rows_after: int
    deleted_rows: int
    c_capped_rows: int
    c_blank_rows: int
    d_updated_rows: int
    merge_ranges_after: int
    warnings: List[str]
    elapsed_seconds: float


# ---------------------------------------------------------------------------
# 表头校验
# ---------------------------------------------------------------------------
def _normalize_header(value: object) -> str:
    if value is None:
        return ""
    text = str(value).replace("\u3000", " ").replace("\xa0", " ")
    return " ".join(text.split()).strip().casefold()


def _collect_header_errors(
    file_name: str,
    row_values: Sequence[object],
    config: ResolvedActivityConfig,
) -> List[str]:
    """根据第 1 行实际值生成中文错误，明确指出文件和 C/D 列。"""
    errors: List[str] = []

    actual_c = row_values[config.col_c_index - 1] if len(row_values) >= config.col_c_index else None
    if _normalize_header(actual_c) != _normalize_header(ACTIVITY_HEADER_C):
        errors.append(
            f"文件“{file_name}”：C 列（{config.col_c_letter} 列）表头为"
            f"“{actual_c if actual_c is not None else '空'}”，"
            f"要求为“{ACTIVITY_HEADER_C}”。"
        )

    actual_d = row_values[config.col_d_index - 1] if len(row_values) >= config.col_d_index else None
    if _normalize_header(actual_d) != _normalize_header(ACTIVITY_HEADER_D):
        errors.append(
            f"文件“{file_name}”：D 列（{config.col_d_letter} 列）表头为"
            f"“{actual_d if actual_d is not None else '空'}”，"
            f"要求为“{ACTIVITY_HEADER_D}”。"
        )
    return errors


def validate_activity_headers(
    path: Path,
    config: Optional[ActivityConfig] = None,
) -> List[str]:
    """
    批量导入时预先检查 C/D 表头，返回中文错误列表（空列表=通过）。

    只读方式加载，不修改源文件；这样界面可以在导入阶段就弹窗指出
    哪个文件的哪一列不符合活动模板要求。
    """
    resolved = (config or ActivityConfig()).resolve()
    target = Path(path)
    try:
        workbook = load_workbook(target, read_only=True, data_only=True)
    except Exception as exc:
        raise ActivityError(f"无法读取文件“{target.name}”：{exc}") from exc

    try:
        try:
            worksheet, _index, _warnings = _select_target_sheet(workbook.worksheets)
        except CleanerError as exc:
            return [f"文件“{target.name}”：{exc}"]

        try:
            row = next(worksheet.iter_rows(min_row=1, max_row=1, values_only=True), ())
        except Exception as exc:
            return [f"文件“{target.name}”：无法读取第 1 行表头：{exc}"]
        return _collect_header_errors(target.name, row, resolved)
    finally:
        workbook.close()


# ---------------------------------------------------------------------------
# 合并单元格快照与重映射
# ---------------------------------------------------------------------------
@dataclass
class _MergedSnapshot:
    min_col: int
    min_row: int
    max_col: int
    max_row: int
    coord: str
    anchor_value: object
    anchor_style: object


def _capture_data_merges(worksheet: Worksheet) -> List[_MergedSnapshot]:
    snapshots: List[_MergedSnapshot] = []
    for merged in list(worksheet.merged_cells.ranges):
        # 只处理完全位于数据区的合并区域；表头合并保持原样。
        if merged.min_row < DATA_START_ROW:
            continue
        anchor = _cell_at(worksheet, merged.min_row, merged.min_col)
        if anchor is None:
            continue
        snapshots.append(
            _MergedSnapshot(
                min_col=merged.min_col,
                min_row=merged.min_row,
                max_col=merged.max_col,
                max_row=merged.max_row,
                coord=str(merged.coord),
                anchor_value=anchor.value,
                anchor_style=copy(anchor._style),
            )
        )
    return snapshots


def _unmerge_data_merges(worksheet: Worksheet, snapshots: Sequence[_MergedSnapshot]) -> None:
    for snapshot in snapshots:
        try:
            worksheet.unmerge_cells(snapshot.coord)
        except Exception:
            # 范围可能已经被 openpyxl 内部整理过；继续尝试其他区域。
            pass


def _split_runs(rows: Sequence[int]) -> List[List[int]]:
    if not rows:
        return []
    runs: List[List[int]] = [[rows[0]]]
    for row in rows[1:]:
        if row == runs[-1][-1] + 1:
            runs[-1].append(row)
        else:
            runs.append([row])
    return runs


def _remap_merges(
    worksheet: Worksheet,
    snapshots: Sequence[_MergedSnapshot],
    deleted_sorted: Sequence[int],
    config: ResolvedActivityConfig,
) -> Tuple[int, List[str]]:
    """
    Plan A：保留 D/F（以及数据区其他列）的格式，把原合并区域按剩余行
    切成若干连续段，再重新合并。整段被删的合并区域直接丢弃。
    """
    warnings: List[str] = []
    d_value = int(config.d_value) if float(config.d_value).is_integer() else config.d_value
    deleted_set = set(deleted_sorted)
    created = 0

    for snapshot in snapshots:
        kept_old_rows = [
            row
            for row in range(snapshot.min_row, snapshot.max_row + 1)
            if row not in deleted_set
        ]
        if not kept_old_rows:
            continue

        for run in _split_runs(kept_old_rows):
            new_start = run[0] - bisect_right(deleted_sorted, run[0])
            new_end = run[-1] - bisect_right(deleted_sorted, run[-1])
            if new_start < DATA_START_ROW:
                continue

            if len(run) >= 2:
                try:
                    worksheet.merge_cells(
                        start_row=new_start,
                        start_column=snapshot.min_col,
                        end_row=new_end,
                        end_column=snapshot.max_col,
                    )
                    created += 1
                except Exception as exc:
                    warnings.append(
                        f"合并区域 {get_column_letter(snapshot.min_col)}"
                        f"{snapshot.min_row}:{get_column_letter(snapshot.max_col)}"
                        f"{snapshot.max_row} 重映射失败：{exc}"
                    )
                    continue

            anchor = worksheet.cell(row=new_start, column=snapshot.min_col)
            anchor._style = copy(snapshot.anchor_style)
            # D 列优先使用配置值；其他列（尤其 F 列）保留原左上角内容。
            if snapshot.min_col <= config.col_d_index <= snapshot.max_col:
                anchor.value = d_value
            else:
                anchor.value = snapshot.anchor_value

    return created, warnings


def _flatten_data_merges(
    worksheet: Worksheet,
    snapshots: Sequence[_MergedSnapshot],
    config: ResolvedActivityConfig,
) -> int:
    """
    活动模板的 D/F 列常用纵向合并表示“一组 SKU 共用一个数量”。

    Temu 批量上传按“每一行都必须有 C/D/F 值”校验；合并后只有左上角有值，
    其余行会被判定为 Required information missing。因此这里把数据区合并
    全部展开，并把左上角的值复制到合并覆盖的每一行：
      - D 列统一写用户配置的 d_value（默认 3000）
      - F 等非 D 列沿用原左上角值
    同时复制左上角样式，避免展开后边框/底色丢失。
    """
    d_value = (
        int(config.d_value)
        if float(config.d_value).is_integer()
        else config.d_value
    )
    filled_rows = 0
    for snapshot in snapshots:
        worksheet.unmerge_cells(snapshot.coord)
        for row in range(snapshot.min_row, snapshot.max_row + 1):
            for col in range(snapshot.min_col, snapshot.max_col + 1):
                cell = worksheet.cell(row=row, column=col)
                cell._style = copy(snapshot.anchor_style)
                if snapshot.min_col <= config.col_d_index <= snapshot.max_col:
                    cell.value = d_value
                else:
                    cell.value = snapshot.anchor_value
            filled_rows += 1
    return filled_rows



# ---------------------------------------------------------------------------
# 行压实：活动助手独立版本，进度文案不会出现“第二轮”
# ---------------------------------------------------------------------------
def _compact_activity_rows(
    worksheet: Worksheet,
    row_numbers: Sequence[int],
    stop_event,
    progress: Optional[Callable[[int, str], None]],
) -> None:
    if not row_numbers:
        return

    ordered = sorted(set(row_numbers))
    deleted_set = set(ordered)
    max_row = worksheet.max_row
    if max_row < DATA_START_ROW:
        return

    total_rows = max_row - DATA_START_ROW + 1
    logger.info("活动助手：开始批量删除 %d 行", len(ordered))
    _emit(progress, 35, f"活动助手：正在删除 C 列无效行 {len(ordered)} 行…")

    max_col = worksheet.max_column
    target = DATA_START_ROW
    processed = 0
    for source in range(DATA_START_ROW, max_row + 1):
        if source in deleted_set:
            continue
        if target != source:
            for col in range(1, max_col + 1):
                worksheet._cells.pop((target, col), None)
            old_dimension = worksheet.row_dimensions.pop(source, None)
            worksheet.row_dimensions.pop(target, None)
            if old_dimension is not None:
                old_dimension.index = target
                worksheet.row_dimensions[target] = old_dimension
            for col in range(1, max_col + 1):
                cell = worksheet._cells.pop((source, col), None)
                if cell is not None:
                    cell.row = target
                    worksheet._cells[(target, col)] = cell
        target += 1
        processed += 1
        if processed % 1000 == 0:
            _check_stop(stop_event)
            logger.info("活动助手：已压实 %d/%d 行", processed, total_rows)
            _emit(
                progress,
                35 + min(9, int(9 * processed / max(1, total_rows))),
                f"活动助手：正在整理数据，已处理 {processed}/{total_rows} 行…",
            )

    for key in [key for key in worksheet._cells if key[0] >= target]:
        del worksheet._cells[key]
    for row_index in [row_index for row_index in worksheet.row_dimensions if row_index >= target]:
        worksheet.row_dimensions.pop(row_index, None)

    worksheet._current_row = max(DATA_START_ROW - 1, target - 1)
    _check_stop(stop_event)


# ---------------------------------------------------------------------------
# 核心清洗
# ---------------------------------------------------------------------------
def _assert_activity_headers(
    worksheet: Worksheet,
    file_name: str,
    config: ResolvedActivityConfig,
) -> None:
    try:
        row = next(worksheet.iter_rows(min_row=1, max_row=1, values_only=True), ())
    except Exception as exc:
        raise ActivityHeaderError(f"文件“{file_name}”：无法读取表头：{exc}") from exc
    errors = _collect_header_errors(file_name, row, config)
    if errors:
        raise ActivityHeaderError("\n".join(errors))


def _save_atomically(workbook, target: Path) -> None:
    target = Path(target)
    ensure_output_writable(target)
    temp_path: Optional[Path] = None
    try:
        descriptor, name = tempfile.mkstemp(
            prefix=".excel-activity-",
            suffix=".tmp.xlsx",
            dir=str(target.parent),
        )
        os.close(descriptor)
        temp_path = Path(name)
        workbook.save(temp_path)
        os.replace(temp_path, target)
        temp_path = None
    except PermissionError as exc:
        raise CleanerError(
            "无法写入导出文件：目标文件可能正被 Excel/WPS 占用，或当前账户没有写入权限。"
        ) from exc
    except OSError as exc:
        raise CleanerError(f"保存活动助手结果失败：{exc}") from exc
    finally:
        if temp_path is not None:
            try:
                temp_path.unlink(missing_ok=True)
            except OSError:
                pass


def process_activity_workbook(
    input_path: Path,
    output_path: Path,
    progress: Optional[Callable[[int, str], None]] = None,
    config: Optional[ActivityConfig] = None,
    stop_event=None,
) -> ActivityResult:
    """
    处理一个活动模板，返回统计结果。异常时不会保存任何文件。
    """
    started = time.monotonic()
    source = Path(input_path)
    target = Path(output_path)
    resolved = (config or ActivityConfig()).resolve()

    if not source.exists():
        raise ActivityError(f"源文件不存在：{source}")
    ensure_output_writable(target)
    _emit(progress, 2, "活动助手：正在读取工作簿…")

    workbook = None
    try:
        try:
            workbook = load_workbook(source, data_only=False, keep_links=False)
        except Exception as exc:
            raise ActivityError(f"无法打开文件“{source.name}”：{exc}") from exc

        worksheet, sheet_index, warnings = _select_target_sheet(workbook.worksheets)
        _emit(progress, 6, f"活动助手：目标工作表：{worksheet.title}（第 {sheet_index} 个）")
        _assert_activity_headers(worksheet, source.name, resolved)
        _check_stop(stop_event)

        data_rows = _collect_data_rows(worksheet)
        if not data_rows:
            raise ActivityError(
                f"文件“{source.name}”的第 3 行起没有可处理的数据。"
            )
        _emit(progress, 10, f"活动助手：找到 {len(data_rows)} 行数据，开始转换 C 列…")

        merges = _capture_data_merges(worksheet)
        if merges:
            # 先展平并复制合并区域的值，确保 Temu 上传时每一行都有 C/D/F。
            _flatten_data_merges(worksheet, merges, resolved)
        deleted_rows: List[int] = []
        c_capped = 0
        c_blank = 0

        # 1) 先按原行号处理 C/D；删除在最后一次性压实。
        for position, row in enumerate(data_rows, start=1):
            if position % 1000 == 0:
                _check_stop(stop_event)
                _emit(
                    progress,
                    10 + min(15, int(15 * position / max(1, len(data_rows)))),
                    f"活动助手：正在转换 C 列 {position}/{len(data_rows)} 行…",
                )

            c_cell = _cell_at(worksheet, row, resolved.col_c_index)
            if c_cell is None:
                c_cell = worksheet.cell(row=row, column=resolved.col_c_index)
            value = _to_number(c_cell.value)
            if value is None:
                if _is_blank(c_cell.value):
                    c_blank += 1
                # 非空但非数字同样安全保留，不覆盖原值。
            elif value >= resolved.c_threshold:
                replacement = (
                    int(resolved.c_replacement)
                    if float(resolved.c_replacement).is_integer()
                    else resolved.c_replacement
                )
                c_cell.value = replacement
                c_capped += 1
            else:
                deleted_rows.append(row)

        d_value = (
            int(resolved.d_value)
            if float(resolved.d_value).is_integer()
            else resolved.d_value
        )
        for row in data_rows:
            d_cell = _cell_at(worksheet, row, resolved.col_d_index)
            if d_cell is None:
                d_cell = worksheet.cell(row=row, column=resolved.col_d_index)
            if isinstance(d_cell, MergedCell):
                # 合并区域非左上角单元格不可写；可见值由左上角提供。
                continue
            d_cell.value = d_value

        _emit(
            progress,
            30,
            f"活动助手：C 列处理完成，删除 {len(deleted_rows)} 行，"
            f"统一 D 列 {len(data_rows)} 行…",
        )
        _check_stop(stop_event)

        # 2) 一次性压实删除行；仍复用核价助手的先进压实实现。
        if deleted_rows:
            _delete_contiguous_rows(
                worksheet,
                deleted_rows,
                stop_event=stop_event,
                progress=None,
            )
        _emit(progress, 50, "活动助手：合并区域已展平填充，正在同步格式…")
        _check_stop(stop_event)

        # 3) 删除行后同步各类区域。
        _emit(progress, 64, "活动助手：正在同步下拉菜单、条件格式和筛选范围…")
        if not _remap_data_validations(worksheet, deleted_rows, set(deleted_rows)):
            warnings.append("数据验证范围同步失败，请在 Excel 中检查。")
        if not _remap_conditional_formatting(worksheet, deleted_rows, set(deleted_rows)):
            warnings.append("条件格式范围同步失败，请在 Excel 中检查。")
        if not _remap_auto_filter(worksheet, deleted_rows, set(deleted_rows)):
            warnings.append("筛选范围同步失败，请在 Excel 中检查。")
        if not _remap_tables(worksheet, deleted_rows, set(deleted_rows)):
            warnings.append("表格范围同步失败，请在 Excel 中检查。")
        try:
            _clear_filters(worksheet)
        except Exception:
            pass

        _check_stop(stop_event)
        _emit(progress, 84, "活动助手：正在保存结果…")

        # 让 Excel 打开时定位在目标表，其他表保持原样。
        try:
            workbook.active = sheet_index - 1
        except Exception:
            pass
        _check_stop(stop_event)
        _save_atomically(workbook, target)

        elapsed = time.monotonic() - started
        _emit(progress, 100, f"活动助手：完成，已导出 {target.name}")
        logger.info(
            "活动助手完成：%s -> %s，删除 %d 行，D 列更新 %d 行，耗时 %.2fs",
            source,
            target,
            len(deleted_rows),
            len(data_rows),
            elapsed,
        )
        return ActivityResult(
            input_path=source,
            output_path=target,
            sheet_name=worksheet.title,
            sheet_index=sheet_index,
            data_rows_before=len(data_rows),
            data_rows_after=len(data_rows) - len(deleted_rows),
            deleted_rows=len(deleted_rows),
            c_capped_rows=c_capped,
            c_blank_rows=c_blank,
            d_updated_rows=len(data_rows),
            merge_ranges_after=len(worksheet.merged_cells.ranges),
            warnings=warnings,
            elapsed_seconds=elapsed,
        )
    except ProcessInterruptedError:
        raise
    except ActivityError:
        raise
    except CleanerError:
        raise
    except Exception as exc:
        logger.exception("活动助手处理异常：%s", source)
        raise ActivityError(f"活动助手处理失败：{exc}") from exc
    finally:
        if workbook is not None:
            try:
                workbook.close()
            except Exception:
                pass


def split_activity_workbook(
    cleaned_path: Path,
    output_dir: Path,
    base_stem: str,
    max_rows: int = ACTIVITY_MAX_ROWS,
    progress: Optional[Callable[[int, str], None]] = None,
    stop_event=None,
) -> List[Path]:
    """
    将已清洗的活动工作簿按第三张表的数据行数拆分。

    - 第一、二张表原样保留，第三张表保留表头/说明行；
    - 每个分片最多 max_rows 行数据，文件名为 <base_stem>_cleaned_1.xlsx 等；
    - 通过删除分片范围外的数据行复用现有压实/格式同步逻辑。
    """
    if max_rows < 1:
        raise ActivityError("活动表拆分阈值必须大于 0。")
    source = Path(cleaned_path)
    target_dir = Path(output_dir)
    if not source.exists():
        raise ActivityError(f"待拆分的活动文件不存在：{source}")

    workbook = None
    try:
        workbook = load_workbook(source, data_only=False, keep_links=False)
        worksheet, sheet_index, _ = _select_target_sheet(workbook.worksheets)
        data_rows = _collect_data_rows(worksheet)
    finally:
        if workbook is not None:
            workbook.close()

    total_rows = len(data_rows)
    if total_rows == 0:
        raise ActivityError(f"文件“{source.name}”没有可拆分的活动数据。")
    if total_rows <= max_rows:
        raise ActivityError(
            f"文件“{source.name}”只有 {total_rows} 行，未超过 {max_rows} 行，无需拆分。"
        )

    chunk_count = (total_rows + max_rows - 1) // max_rows
    outputs: List[Path] = []
    _emit(progress, 0, f"活动助手：共 {total_rows} 行，超过 {max_rows} 行，拆分为 {chunk_count} 个文件…")

    for chunk_index in range(chunk_count):
        _check_stop(stop_event)
        start = chunk_index * max_rows
        end = min(start + max_rows, total_rows)
        first_row = data_rows[start]
        last_row = data_rows[end - 1]

        workbook = load_workbook(source, data_only=False, keep_links=False)
        try:
            worksheet, sheet_index, _ = _select_target_sheet(workbook.worksheets)
            current_rows = _collect_data_rows(worksheet)
            if len(current_rows) != total_rows:
                raise ActivityError(
                    f"拆分时数据行数发生变化（{len(current_rows)} != {total_rows}），请重试。"
                )
            delete_rows = [row for row in current_rows if row < first_row or row > last_row]
            if delete_rows:
                _delete_contiguous_rows(
                    worksheet,
                    delete_rows,
                    stop_event=stop_event,
                    progress=None,
                )
                _remap_data_validations(worksheet, delete_rows, set(delete_rows))
                _remap_conditional_formatting(worksheet, delete_rows, set(delete_rows))
                _remap_auto_filter(worksheet, delete_rows, set(delete_rows))
                _remap_tables(worksheet, delete_rows, set(delete_rows))
                try:
                    _clear_filters(worksheet)
                except Exception:
                    pass

            target = target_dir / f"{base_stem}_cleaned_{chunk_index + 1}.xlsx"
            ensure_output_writable(target)
            try:
                workbook.active = sheet_index - 1
            except Exception:
                pass
            _save_atomically(workbook, target)
            outputs.append(target)
        finally:
            try:
                workbook.close()
            except Exception:
                pass

        _check_stop(stop_event)
        pct = int(100 * (chunk_index + 1) / chunk_count)
        _emit(
            progress,
            pct,
            f"活动助手：已生成拆分文件 {chunk_index + 1}/{chunk_count}：{outputs[-1].name}",
        )

    logger.info("活动助手拆分完成：%s -> %d 个文件", source, len(outputs))
    return outputs

