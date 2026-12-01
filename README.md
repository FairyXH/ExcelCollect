<div align="center">
  <h1>ExcelCollect</h1>
  <p>以首个工作簿为模板、批量合并同目录 Excel 数据区的 Windows GUI 工具</p>
  <img alt="Python" src="https://img.shields.io/badge/Python-3.10%2B-3776AB?logo=python&logoColor=white"> <img alt="Tkinter" src="https://img.shields.io/badge/GUI-Tkinter-4B8BBE"> <img alt="openpyxl" src="https://img.shields.io/badge/openpyxl-3.1%2B-217346"> <img alt="Platform" src="https://img.shields.io/badge/Platform-Windows-0078D6">
</div>

<p align="center">
🇨🇳 <a href="./README.md">简体中文</a> | 🇺🇸 <a href="./README.en.md">English</a>
</p>

## 目录

- [简介](#简介)
- [特性](#特性)
- [环境要求](#环境要求)
- [安装](#安装)
- [快速开始](#快速开始)
- [使用说明](#使用说明)
- [API 参考](#api-参考)
- [配置](#配置)
- [项目结构](#项目结构)
- [常见问题](#常见问题)
- [贡献](#贡献)
- [许可证](#许可证)

## 简介

ExcelCollect 是一个基于 Python、tkinter/ttk 与 openpyxl 的 Excel 批量合并工具。

核心策略：**不新建空白工作簿，而是加载第一个 `.xlsx` 作为输出模板**，删除模板的数据区，再把其余文件的数据行逐行追加进去。这样模板自带的字体、边框、填充、对齐、数字格式、保护、列宽、行高、合并单元格和数据验证都能保留。

> [!NOTE]
> 本工具只处理 `.xlsx`。`.xlsm`（宏）、外部链接、依赖 Excel 计算引擎的公式不在当前版本范围内。

## 特性

| 特性 | 说明 |
|---|---|
| 文件夹选择/拖拽 | 支持选择目录，也支持拖拽目录到路径输入框（`tkinterdnd2`） |
| 文件过滤 | 忽略 `~$*.xlsx` 临时文件与已存在的 `合并结果.xlsx` |
| 自动表头检测 | 扫描前 20 行，按非空数量、文本比例、字段特征、下一行是否有数据打分 |
| 手动兜底 | 自动检测失败时使用「表头行」输入值 |
| Sheet 策略 | 仅第一个 Sheet 或全部 Sheet；缺失同名 Sheet 记录警告并跳过 |
| 样式保留 | 值、公式、字体、边框、填充、对齐、数字格式、保护、列宽、行高、合并单元格、数据验证 |
| 验证范围扩展 | 可选把数据验证区域扩大到合并后的末行 |
| 后台线程 | 读取与合并在线程中执行，主线程用 `queue.Queue` + `root.after` 刷新 |
| 异常处理 | 覆盖损坏文件、权限不足、Sheet 不存在、空文件夹 |
| 日志面板 | 分级日志（info/warn/error），可清空 |
| 打包 | `构建.bat` / PyInstaller 单文件窗口程序 |

## 环境要求

- Windows（拖拽与 DPI 适配面向 Windows）
- Python 3.10+（代码使用 `list[...]`、`dict[...]`、`tuple[...]` 与 `from __future__ import annotations`）
- 依赖见 `requirements.txt`：`openpyxl>=3.1.0`、`tkinterdnd2>=0.4.2`、`pillow>=10.0.0`、`pyinstaller>=6.0.0`
- `tkinter` 通常随 Windows Python 安装包提供；缺失需重装 Python 并勾选 Tcl/Tk

## 安装

```powershell
python -m venv .venv
.\.venv\Scripts\activate
python -m pip install -r requirements.txt
```

## 快速开始

```powershell
python main.py
```

最小流程：

1. 选择包含 `.xlsx` 的文件夹（或拖拽目录进去）。
2. 保持「自动表头」勾选。
3. 「数据开始行」填 `自动`。
4. 点击「开始合并」。
5. 结果输出到所选目录下的 `合并结果.xlsx`。

## 使用说明

### 表头检测评分

`detector.detect_header_row(ws, scan_limit=20)` 对每行打分：

```text
score = 非空数 * 2
      + 文本比例 * 3
      + 字段特征命中数 * 4
      + 唯一值比例 * 2
      + (下一行有数据 ? 6 : 0)
```

- 字段特征来自 `FIELD_HINTS`：`姓名 / 名称 / 编号 / 学号 / 工号 / 日期 / 时间 / 地址 / 电话 / 手机 / 邮箱 / 班级 / 部门 / 成绩 / 金额 / 数量 / 状态 / 备注 / 说明 / 类型 / 编码 / id / name / date / time / status`。
- 非空单元格少于 2 个的行直接跳过。
- 行号从 1 开始（1-based）。
- 无可信表头时返回 `HeaderDetection(row=None, score=0, ...)`，回退到手动表头行。

### 行号解析

`detector.resolve_rows(ws, auto_detect, manual_header, manual_start)`：

- `auto_detect=True` 且检测成功 → 用检测到的表头行；否则用 `manual_header`。
- `manual_start > 0` → 用该行作为数据起始；否则用 `header + 1`。
- 校验：表头行 ≥ 1，且数据起始行必须大于表头行。

### Sheet 策略

- 默认只处理活动 Sheet（`wb.active`）。
- 勾选「全部 Sheet」后，以**模板文件的 Sheet 名列表**为基准，逐个在源文件中查找同名 Sheet；缺失则记录 warning 并跳过。

### 样式与结构保留边界

程序保留：单元格值、公式文本、字体、边框、填充、对齐、数字格式、保护、列宽、行高、合并单元格、数据验证。

程序不处理：外部链接、宏（`.xlsm`）、需要 Excel 计算引擎才求值的公式。启用「扩展数据验证」时，区域型验证会按本次合并后的末行扩大范围。

## API 参考

本项目是可导入的 Python 包结构（无 `__init__.py`，模块平铺在根目录），对外主要接口如下：

| 名称 | 签名 | 返回 | 说明 |
|---|---|---|---|
| `ExcelMergerApp` | `()` | GUI 实例 | Tkinter 应用，`run()` 进入主循环 |
| `ExcelMerger` | `(options: MergeOptions, log=None, progress=None)` | 合并器 | 核心合并逻辑，不依赖 GUI |
| `ExcelMerger.scan_files` | `@staticmethod (folder: str) -> list[Path]` | 文件列表 | 扫描并过滤 `.xlsx` |
| `ExcelMerger.run` | `(folder: str) -> MergeResult` | `MergeResult` | 执行合并 |
| `detect_header_row` | `(ws, scan_limit: int = 20) -> HeaderDetection` | 检测结果 | 表头评分 |
| `resolve_rows` | `(ws, auto_detect: bool, manual_header: int, manual_start: int) -> tuple[int, int, str]` | `(header, start, reason)` | 行号解析 |
| `copy_cell` | `(source, target, keep_style: bool, keep_formula: bool) -> None` | `None` | 复制单元格 |
| `copy_dimensions` | `(source_ws, target_ws) -> None` | `None` | 复制列宽/行高 |
| `remove_data_rows` | `(ws, data_start_row: int) -> None` | `None` | 删除模板数据区 |
| `expand_validations` | `(ws, data_start_row: int, data_end_row: int, enabled: bool) -> None` | `None` | 扩展数据验证范围 |
| `is_blank_row` | `(row: tuple) -> bool` | `bool` | 判断空行 |
| `MergeWorker` | `(request: WorkerRequest, output_queue: Queue) -> None` | 工作线程封装 | `start()` 启动 |
| `MergeOptions` | dataclass | — | 合并选项 |
| `MergeResult` | dataclass | — | `output_path / file_count / row_count / sheet_count` |

## 配置

无配置文件。以下为 `MergeOptions` 字段（由 GUI 映射）：

| 字段 | 类型 | 默认值 | 说明 |
|---|---|---|---|
| `auto_header` | bool | `True` | 启用自动表头检测 |
| `header_row` | int | `1` | 手动表头行（1-based） |
| `data_start_row` | int | `0` | `0` 表示自动取表头下一行 |
| `all_sheets` | bool | `False` | 处理全部同名 Sheet |
| `keep_style` | bool | `True` | 复制样式 |
| `keep_validation` | bool | `True` | 保留数据验证 |
| `expand_validation` | bool | `True` | 扩展验证范围到末行 |
| `keep_formula` | bool | `True` | 复制公式文本 |

## 项目结构

```text
ExcelCollect/
├── main.py          # 启动入口：ExcelMergerApp().run()
├── gui.py           # tkinter/ttk 界面、拖拽、事件循环、日志面板
├── worker.py        # 后台线程与队列消息
├── merger.py        # 合并业务流程（扫描/追加/输出）
├── excel_utils.py   # openpyxl 复制、删行、验证范围工具
├── detector.py      # 表头检测与行号解析
├── requirements.txt
├── 构建.bat         # PyInstaller 打包
└── ExcelCollect.exe # 已打包产物（Windows）
```

## 常见问题

- **提示「文件夹不存在或不可访问」**：`scan_files` 会抛 `NotADirectoryError`，确认路径与权限。
- **表头识别错位**：工作表前几行有标题/说明行时，取消自动检测，手动填表头行与数据起始行。
- **某些文件被跳过**：文件名以 `~$` 开头（Excel 临时锁文件）或文件名为 `合并结果.xlsx` 时会被忽略。
- **公式变成静态值？** 默认 `keep_formula=True` 复制的是公式文本；但 `.xlsm` 宏与外部链接不在支持范围。
- **合并后样式错乱**：确认「保留样式」开启；源文件列宽与模板差异过大时会以模板为准。
- **拖拽无效**：`tkinterdnd2` 未安装或被 PyInstaller 漏打包，检查依赖。
- **打包后运行报缺模块**：用 `--onefile --windowed` 打包时确认 `tkinterdnd2` 的数据文件已收集；调试时去掉 `--windowed` 看控制台输出。

## 贡献

- 核心逻辑与 GUI 分离：新逻辑放 `merger.py` / `excel_utils.py`，不要写进 `gui.py`。
- 保持 `MergeOptions` 冻结 dataclass 的不可变约定。
- 修改表头评分规则前，用真实表格回归 `detect_header_row`。
- 提交前至少跑一次「单 Sheet + 全部 Sheet」两种模式。

## 许可证

未声明 License。
