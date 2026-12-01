<div align="center">
  <h1>ExcelCollect</h1>
  <p>A Windows GUI tool that batch-merges Excel data regions using the first workbook as the output template</p>
  <img alt="Python" src="https://img.shields.io/badge/Python-3.10%2B-3776AB?logo=python&logoColor=white"> <img alt="Tkinter" src="https://img.shields.io/badge/GUI-Tkinter-4B8BBE"> <img alt="openpyxl" src="https://img.shields.io/badge/openpyxl-3.1%2B-217346"> <img alt="Platform" src="https://img.shields.io/badge/Platform-Windows-0078D6">
</div>

<p align="center">
🇨🇳 <a href="./README.md">简体中文</a> | 🇺🇸 <a href="./README.en.md">English</a>
</p>

## Table of Contents

- [Introduction](#introduction)
- [Features](#features)
- [Requirements](#requirements)
- [Installation](#installation)
- [Quick Start](#quick-start)
- [Usage](#usage)
- [API Reference](#api-reference)
- [Configuration](#configuration)
- [Project Structure](#project-structure)
- [FAQ](#faq)
- [Contributing](#contributing)
- [License](#license)

## Introduction

ExcelCollect is an Excel batch-merge tool built on Python, tkinter/ttk, and openpyxl.

Core strategy: **it never creates a blank workbook. It loads the first `.xlsx` as the output template**, deletes the template's data region, then appends the data rows of the remaining files one by one. That preserves the template's fonts, borders, fills, alignment, number formats, protection, column widths, row heights, merged cells, and data validation.

> [!NOTE]
> Only `.xlsx` is supported. `.xlsm` (macros), external links, and formulas that require the Excel calculation engine are out of scope for this version.

## Features

| Feature | Description |
|---|---|
| Folder pick/drop | Choose a directory or drag one onto the path entry (`tkinterdnd2`) |
| File filtering | Ignores `~$*.xlsx` temp files and an existing `合并结果.xlsx` |
| Auto header detection | Scans the first 20 rows, scoring non-empty count, text ratio, field hints, and whether the next row has data |
| Manual fallback | Uses the "Header row" input when detection fails |
| Sheet strategy | First sheet only, or all sheets; missing same-named sheets log a warning and are skipped |
| Style preservation | Values, formulas, fonts, borders, fills, alignment, number formats, protection, widths, heights, merges, validations |
| Validation expansion | Optionally extends data validation to the merged last row |
| Background thread | Reading and merging run in a worker; the UI refreshes via `queue.Queue` + `root.after` |
| Error handling | Corrupted files, permission errors, missing sheets, empty folders |
| Log panel | Leveled log (info/warn/error), clearable |
| Packaging | `构建.bat` / PyInstaller single-file windowed build |

## Requirements

- Windows (drag-and-drop and DPI handling target Windows)
- Python 3.10+ (the code uses `list[...]`, `dict[...]`, `tuple[...]` with `from __future__ import annotations`)
- Dependencies from `requirements.txt`: `openpyxl>=3.1.0`, `tkinterdnd2>=0.4.2`, `pillow>=10.0.0`, `pyinstaller>=6.0.0`
- `tkinter` normally ships with the Windows Python installer; if missing, reinstall Python with the Tcl/Tk component

## Installation

```powershell
python -m venv .venv
.\.venv\Scripts\activate
python -m pip install -r requirements.txt
```

## Quick Start

```powershell
python main.py
```

Minimal flow:

1. Select the folder containing `.xlsx` files (or drag it in).
2. Keep "Auto header" checked.
3. Set "Data start row" to `Auto`.
4. Click "Start merge".
5. The result is written to `合并结果.xlsx` in the selected directory.

## Usage

### Header Detection Scoring

`detector.detect_header_row(ws, scan_limit=20)` scores each row:

```text
score = non_empty_count * 2
      + text_ratio * 3
      + hint_matches * 4
      + unique_ratio * 2
      + (next row has data ? 6 : 0)
```

- Field hints come from `FIELD_HINTS`: `姓名 / 名称 / 编号 / 学号 / 工号 / 日期 / 时间 / 地址 / 电话 / 手机 / 邮箱 / 班级 / 部门 / 成绩 / 金额 / 数量 / 状态 / 备注 / 说明 / 类型 / 编码 / id / name / date / time / status`.
- Rows with fewer than 2 non-empty cells are skipped.
- Row numbers are 1-based.
- With no credible header it returns `HeaderDetection(row=None, score=0, ...)` and falls back to the manual row.

### Row Resolution

`detector.resolve_rows(ws, auto_detect, manual_header, manual_start)`:

- `auto_detect=True` with a successful detection → detected header row; otherwise `manual_header`.
- `manual_start > 0` → that row starts the data; otherwise `header + 1`.
- Validation: header row ≥ 1 and data start must be greater than the header row.

### Sheet Strategy

- By default only the active sheet (`wb.active`) is processed.
- With "All sheets" checked, the **template file's sheet-name list** is the baseline; each name is looked up in every source file, and a missing one logs a warning and is skipped.

### Preservation Boundaries

Preserved: cell values, formula text, fonts, borders, fills, alignment, number formats, protection, column widths, row heights, merged cells, data validation.

Not handled: external links, macros (`.xlsm`), formulas that only the Excel engine can evaluate. When "Expand data validation" is on, region-based validations are widened to the merged last row.

## API Reference

The project is a flat module layout (no `__init__.py`). Main interfaces:

| Name | Signature | Returns | Description |
|---|---|---|---|
| `ExcelMergerApp` | `()` | GUI instance | Tkinter app; `run()` enters the main loop |
| `ExcelMerger` | `(options: MergeOptions, log=None, progress=None)` | merger | Core merge logic, GUI-independent |
| `ExcelMerger.scan_files` | `@staticmethod (folder: str) -> list[Path]` | File list | Scan and filter `.xlsx` |
| `ExcelMerger.run` | `(folder: str) -> MergeResult` | `MergeResult` | Execute the merge |
| `detect_header_row` | `(ws, scan_limit: int = 20) -> HeaderDetection` | Detection result | Header scoring |
| `resolve_rows` | `(ws, auto_detect: bool, manual_header: int, manual_start: int) -> tuple[int, int, str]` | `(header, start, reason)` | Row resolution |
| `copy_cell` | `(source, target, keep_style: bool, keep_formula: bool) -> None` | `None` | Copy a cell |
| `copy_dimensions` | `(source_ws, target_ws) -> None` | `None` | Copy widths/heights |
| `remove_data_rows` | `(ws, data_start_row: int) -> None` | `None` | Delete template data region |
| `expand_validations` | `(ws, data_start_row: int, data_end_row: int, enabled: bool) -> None` | `None` | Extend validation range |
| `is_blank_row` | `(row: tuple) -> bool` | `bool` | Blank-row check |
| `MergeWorker` | `(request: WorkerRequest, output_queue: Queue) -> None` | worker wrapper | `start()` launches it |
| `MergeOptions` | dataclass | — | Merge options |
| `MergeResult` | dataclass | — | `output_path / file_count / row_count / sheet_count` |

## Configuration

No config file. These are the `MergeOptions` fields (mapped from the GUI):

| Field | Type | Default | Description |
|---|---|---|---|
| `auto_header` | bool | `True` | Enable auto header detection |
| `header_row` | int | `1` | Manual header row (1-based) |
| `data_start_row` | int | `0` | `0` means header + 1 |
| `all_sheets` | bool | `False` | Process all same-named sheets |
| `keep_style` | bool | `True` | Copy styles |
| `keep_validation` | bool | `True` | Keep data validation |
| `expand_validation` | bool | `True` | Extend validation to the last row |
| `keep_formula` | bool | `True` | Copy formula text |

## Project Structure

```text
ExcelCollect/
├── main.py          # Entry: ExcelMergerApp().run()
├── gui.py           # tkinter/ttk UI, drag-drop, event loop, log panel
├── worker.py        # Background thread and queue messages
├── merger.py        # Merge business flow (scan/append/output)
├── excel_utils.py   # openpyxl copy, row removal, validation-range helpers
├── detector.py      # Header detection and row resolution
├── requirements.txt
├── 构建.bat         # PyInstaller packaging
└── ExcelCollect.exe # Prebuilt artifact (Windows)
```

## FAQ

- **"Folder does not exist or is inaccessible"**: `scan_files` raises `NotADirectoryError`; verify the path and permissions.
- **Wrong header row detected**: when the sheet has title/description rows on top, disable auto detection and set the header and data-start rows manually.
- **Some files are skipped**: names starting with `~$` (Excel lock files) and `合并结果.xlsx` are ignored by design.
- **Formulas became static?** With `keep_formula=True` the formula text is copied; however `.xlsm` macros and external links are unsupported.
- **Styles look wrong after merging**: confirm "Keep styles" is on; when source column widths differ from the template, the template wins.
- **Drag-and-drop does nothing**: `tkinterdnd2` is missing or was not bundled by PyInstaller; check the dependency.
- **Packaged build reports a missing module**: ensure `tkinterdnd2` data files are collected with `--onefile --windowed`; drop `--windowed` while debugging to see console output.

## Contributing

- Keep core logic separate from the GUI: new logic goes in `merger.py` / `excel_utils.py`, not `gui.py`.
- Respect the frozen-dataclass immutability of `MergeOptions`.
- Regression-test `detect_header_row` against real spreadsheets before changing scoring.
- Run both single-sheet and all-sheets modes before submitting.

## License

No license declared.
