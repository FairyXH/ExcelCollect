"""openpyxl复制、合并单元格和数据验证辅助函数。"""
from __future__ import annotations

from copy import copy
from typing import Any

from openpyxl.cell.cell import MergedCell
from openpyxl.formula.translate import Translator
from openpyxl.utils import get_column_letter


def is_blank_row(row: tuple[Any, ...]) -> bool:
    return all(cell.value is None or str(cell.value).strip() == "" for cell in row)


def copy_cell(source: Any, target: Any, keep_style: bool, keep_formula: bool) -> None:
    value = source.value
    if not keep_formula and isinstance(value, str) and value.startswith("="):
        value = None
    elif keep_formula and isinstance(value, str) and value.startswith("="):
        try:
            value = Translator(value, origin=source.coordinate).translate_formula(target.coordinate)
        except (KeyError, ValueError):
            pass
    target.value = value
    if keep_style and not isinstance(source, MergedCell):
        target._style = copy(source._style)
        target.font = copy(source.font)
        target.fill = copy(source.fill)
        target.border = copy(source.border)
        target.alignment = copy(source.alignment)
        target.protection = copy(source.protection)
        target.number_format = source.number_format


def copy_dimensions(source_ws: Any, target_ws: Any) -> None:
    for key, value in source_ws.column_dimensions.items():
        target_ws.column_dimensions[key].width = value.width
        target_ws.column_dimensions[key].hidden = value.hidden
        target_ws.column_dimensions[key].bestFit = value.bestFit
    for key, value in source_ws.row_dimensions.items():
        target_ws.row_dimensions[key].height = value.height
        target_ws.row_dimensions[key].hidden = value.hidden


def remove_data_rows(ws: Any, data_start_row: int) -> None:
    if ws.max_row < data_start_row:
        return
    for merged in list(ws.merged_cells.ranges):
        if merged.min_row >= data_start_row:
            ws.unmerge_cells(str(merged))
    ws.delete_rows(data_start_row, ws.max_row - data_start_row + 1)


def expand_validations(ws: Any, data_start_row: int, data_end_row: int, enabled: bool) -> None:
    if not enabled or data_end_row < data_start_row:
        return
    for validation in ws.data_validations.dataValidation:
        ranges = []
        for cell_range in validation.sqref.ranges:
            start_row = max(data_start_row, cell_range.min_row)
            ranges.append(
                f"{get_column_letter(cell_range.min_col)}{start_row}:"
                f"{get_column_letter(cell_range.max_col)}{max(data_end_row, cell_range.max_row)}"
            )
        if ranges:
            validation.sqref = " ".join(ranges)
