# Excel批量合并工具

基于 Python、tkinter/ttk 和 openpyxl 的 Windows Excel 批量合并 GUI 工具。程序使用第一个 Excel 工作簿作为输出模板，删除模板数据区后追加其它文件数据。

## 功能

- 选择或拖拽文件夹，自动扫描 `.xlsx` 文件。
- 忽略 `~$*.xlsx` 和已有的 `合并结果.xlsx`。
- 扫描前20行，按非空数量、文本比例、字段特征、下一行数据自动检测表头。
- 支持第一个 Sheet 或所有 Sheet；缺失同名 Sheet 时记录警告并跳过。
- 保留单元格值、公式、字体、边框、填充、对齐、数字格式、保护、列宽、行高、合并单元格和数据验证。
- 可选自动扩大数据验证范围到合并后的末行。
- 工作线程执行 Excel 读取和合并，主线程使用 `queue.Queue` 和 `root.after` 更新 GUI。
- 捕获损坏文件、权限不足、Sheet 不存在和空文件夹等异常。

## 安装

```powershell
python -m venv .venv
.\.venv\Scripts\activate
python -m pip install -r requirements.txt
```

`tkinter` 通常随 Windows Python 安装包提供。若缺少 tkinter，请重新安装 Python 并勾选 Tcl/Tk 组件。

## 运行

```powershell
python main.py
```

## 使用

1. 选择包含 Excel 文件的文件夹，或将文件夹拖到路径输入框。
2. 默认启用自动表头检测，检测失败时使用“表头行”输入值。
3. “数据开始行”输入“自动”时使用表头下一行；输入数字时使用手动行号。
4. 所有 Sheet 模式按照第一个模板文件的 Sheet 名称处理。
5. 输出文件保存为所选目录下的 `合并结果.xlsx`。

## PyInstaller 打包

```powershell
python -m PyInstaller --onefile --windowed --name "Excel批量合并工具" main.py
```

输出文件：`dist\Excel批量合并工具.exe`。调试打包异常时可去掉 `--windowed`。也可以执行：

```powershell
.\构建.bat
```

## 项目结构

```text
ExcelCollect/
├── main.py          # 启动入口
├── gui.py           # tkinter/ttk界面和事件循环
├── worker.py        # 后台线程和队列消息
├── merger.py        # 合并业务流程
├── excel_utils.py   # openpyxl复制和验证范围工具
├── detector.py      # 表头检测和行号解析
├── requirements.txt
└── README.md
```

## 结构保留边界

程序不会重新创建空白工作簿，而是加载第一个文件作为模板。普通列表验证、引用区域和名称管理器定义会随模板工作簿保留；数据区域型验证启用自动扩展后会扩大到本次合并数据末行。外部链接、宏文件 `.xlsm` 和需要 Excel 计算引擎执行的公式不在本版本范围内。
