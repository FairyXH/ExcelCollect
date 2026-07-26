"""Excel批量合并核心逻辑，不依赖GUI。"""
from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Any, Callable, Optional

from openpyxl import load_workbook

from detector import resolve_rows
from excel_utils import copy_cell, copy_dimensions, expand_validations, is_blank_row, remove_data_rows


@dataclass(frozen=True)
class MergeOptions:
    auto_header: bool = True
    header_row: int = 1
    data_start_row: int = 0
    all_sheets: bool = False
    keep_style: bool = True
    keep_validation: bool = True
    expand_validation: bool = True
    keep_formula: bool = True


@dataclass(frozen=True)
class MergeResult:
    output_path: str
    file_count: int
    row_count: int
    sheet_count: int


ProgressCallback = Callable[[int, str], None]
LogCallback = Callable[[str, str], None]


class ExcelMerger:
    """以第一个工作簿为模板，删除其数据区后追加各源文件数据。"""

    def __init__(self, options: MergeOptions, log: Optional[LogCallback] = None, progress: Optional[ProgressCallback] = None) -> None:
        self.options = options
        self.log = log or (lambda _level, _message: None)
        self.progress = progress or (lambda _value, _message: None)

    @staticmethod
    def scan_files(folder: str) -> list[Path]:
        root = Path(folder)
        if not root.is_dir():
            raise NotADirectoryError(f"文件夹不存在或不可访问：{folder}")
        return sorted(
            path for path in root.iterdir()
            if path.is_file() and path.suffix.lower() == ".xlsx"
            and not path.name.startswith("~$") and path.name != "合并结果.xlsx"
        )

    def _append_sheet(self, output_ws: Any, source_ws: Any, data_start: int, current_row: int) -> tuple[int, int]:
        copied_rows = 0
        max_column = max(output_ws.max_column, source_ws.max_column)
        for source_row in source_ws.iter_rows(min_row=data_start, max_col=max_column):
            if is_blank_row(source_row):
                continue
            for source_cell in source_row:
                target = output_ws.cell(current_row, source_cell.column)
                copy_cell(source_cell, target, self.options.keep_style, self.options.keep_formula)
            source_dimension = source_ws.row_dimensions.get(source_row[0].row)
            if source_dimension and source_dimension.height is not None:
                output_ws.row_dimensions[current_row].height = source_dimension.height
            current_row += 1
            copied_rows += 1
        return current_row, copied_rows

    def run(self, folder: str) -> MergeResult:
        files = self.scan_files(folder)
        if not files:
            raise FileNotFoundError("文件夹内没有可处理的 .xlsx 文件")
        self.log("INFO", f"发现 {len(files)} 个Excel文件：" + "、".join(path.name for path in files))
        output_path = Path(folder) / "合并结果.xlsx"
        output_wb = load_workbook(files[0], data_only=False)
        sheet_names = list(output_wb.sheetnames) if self.options.all_sheets else [output_wb.active.title]
        total_rows = 0
        processed_sheets = 0
        completed_units = 0
        try:
            for sheet_name in sheet_names:
                output_ws = output_wb[sheet_name]
                header, data_start, reason = resolve_rows(
                    output_ws, self.options.auto_header, self.options.header_row, self.options.data_start_row
                )
                self.log("INFO", f"{sheet_name}：表头第{header}行，数据第{data_start}行（{reason}）")
                copy_dimensions(output_ws, output_ws)
                if not self.options.keep_validation:
                    output_ws.data_validations.dataValidation = []
                remove_data_rows(output_ws, data_start)
                current_row = data_start
                sheet_rows = 0
                for path in files:
                    self.log("INFO", f"正在处理：{path.name} / {sheet_name}")
                    source_wb = None
                    try:
                        source_wb = load_workbook(path, data_only=False)
                        if sheet_name not in source_wb.sheetnames:
                            self.log("WARN", f"文件 {path.name} 不存在工作表 {sheet_name}，已跳过")
                            continue
                        source_ws = source_wb[sheet_name]
                        _, source_start, _ = resolve_rows(
                            source_ws, self.options.auto_header, self.options.header_row, self.options.data_start_row
                        )
                        current_row, rows = self._append_sheet(output_ws, source_ws, source_start, current_row)
                        sheet_rows += rows
                    finally:
                        if source_wb is not None:
                            source_wb.close()
                    completed_units += 1
                    self.progress(int(completed_units / max(len(files) * len(sheet_names), 1) * 100), f"{completed_units}/{len(files) * len(sheet_names)}")
                expand_validations(output_ws, data_start, current_row - 1, self.options.expand_validation and self.options.keep_validation)
                total_rows += sheet_rows
                processed_sheets += 1
            output_wb.save(output_path)
        finally:
            output_wb.close()
        self.progress(100, "完成")
        self.log("OK", f"合并完成，共写入 {total_rows} 行，输出：{output_path}")
        return MergeResult(str(output_path), len(files), total_rows, processed_sheets)
