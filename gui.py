"""tkinter + ttk中文图形界面。"""
from __future__ import annotations

import os
import queue
import tkinter as tk
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from tkinter.scrolledtext import ScrolledText
from typing import Any

from merger import MergeOptions
from worker import MergeWorker, WorkerRequest

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
except ImportError:
    DND_FILES = None
    TkinterDnD = None


class ExcelMergerApp:
    def __init__(self) -> None:
        self.root = TkinterDnD.Tk() if TkinterDnD else tk.Tk()
        self.root.title("Excel批量合并工具 (By Zhang)")
        self.root.geometry("760x680")
        self.root.minsize(680, 560)
        self._enable_dpi()
        self.queue: queue.Queue[dict[str, Any]] = queue.Queue()
        self.worker: MergeWorker | None = None
        self._build_variables()
        self._build_ui()
        self.root.after(100, self._poll_queue)

    def _enable_dpi(self) -> None:
        try:
            self.root.tk.call("tk", "scaling", 1.25)
        except tk.TclError:
            pass

    def _build_variables(self) -> None:
        self.folder = tk.StringVar()
        self.auto_header = tk.BooleanVar(value=True)
        self.header_row = tk.StringVar(value="1")
        self.data_start = tk.StringVar(value="自动")
        self.sheet_mode = tk.StringVar(value="first")
        self.keep_style = tk.BooleanVar(value=True)
        self.keep_validation = tk.BooleanVar(value=True)
        self.expand_validation = tk.BooleanVar(value=True)
        self.keep_formula = tk.BooleanVar(value=True)
        self.status = tk.StringVar(value="就绪")

    def _build_ui(self) -> None:
        style = ttk.Style(self.root)
        if "vista" in style.theme_names():
            style.theme_use("vista")
        main = ttk.Frame(self.root, padding=16)
        main.pack(fill="both", expand=True)
        ttk.Label(main, text="Excel批量合并工具 (By Zhang)", font=("Microsoft YaHei UI", 16, "bold")).pack(anchor="w")
        ttk.Label(main, text="选择包含结构相同 Excel 文件的文件夹，合并结果保存为“合并结果.xlsx”。").pack(anchor="w", pady=(4, 14))
        folder_frame = ttk.LabelFrame(main, text="文件夹", padding=10)
        folder_frame.pack(fill="x")
        self.folder_entry = ttk.Entry(folder_frame, textvariable=self.folder)
        self.folder_entry.pack(side="left", fill="x", expand=True)
        ttk.Button(folder_frame, text="选择文件夹", command=self._select_folder).pack(side="left", padx=(8, 0))
        if DND_FILES:
            self.folder_entry.drop_target_register(DND_FILES)
            self.folder_entry.dnd_bind("<<Drop>>", self._drop_folder)
        settings = ttk.LabelFrame(main, text="合并设置", padding=10)
        settings.pack(fill="x", pady=(12, 0))
        ttk.Checkbutton(settings, text="自动检测表头（扫描前20行）", variable=self.auto_header).grid(row=0, column=0, columnspan=3, sticky="w")
        ttk.Label(settings, text="表头行（自动检测失败时使用）：").grid(row=1, column=0, sticky="w", pady=(8, 0))
        ttk.Entry(settings, textvariable=self.header_row, width=10).grid(row=1, column=1, sticky="w", pady=(8, 0))
        ttk.Label(settings, text="数据开始行（自动或数字）：").grid(row=2, column=0, sticky="w", pady=(8, 0))
        ttk.Entry(settings, textvariable=self.data_start, width=10).grid(row=2, column=1, sticky="w", pady=(8, 0))
        ttk.Label(settings, text="Sheet模式：").grid(row=3, column=0, sticky="w", pady=(8, 0))
        ttk.Radiobutton(settings, text="第一个Sheet", value="first", variable=self.sheet_mode).grid(row=3, column=1, sticky="w", pady=(8, 0))
        ttk.Radiobutton(settings, text="所有Sheet", value="all", variable=self.sheet_mode).grid(row=3, column=2, sticky="w", pady=(8, 0))
        options = ttk.Frame(settings)
        options.grid(row=4, column=0, columnspan=3, sticky="w", pady=(10, 0))
        for column, (text, variable) in enumerate((("保留格式", self.keep_style), ("保留数据验证", self.keep_validation), ("自动扩展验证范围", self.expand_validation), ("保留公式", self.keep_formula))):
            ttk.Checkbutton(options, text=text, variable=variable).grid(row=0, column=column, padx=(0, 16), sticky="w")
        settings.columnconfigure(2, weight=1)
        action = ttk.Frame(main)
        action.pack(fill="x", pady=12)
        self.start_button = ttk.Button(action, text="开始合并", command=self._start_merge)
        self.start_button.pack(side="left")
        ttk.Button(action, text="清空日志", command=self._clear_log).pack(side="left", padx=8)
        ttk.Label(action, textvariable=self.status).pack(side="right")
        self.progress = ttk.Progressbar(main, mode="determinate", maximum=100)
        self.progress.pack(fill="x", pady=(0, 10))
        log_frame = ttk.LabelFrame(main, text="运行日志", padding=6)
        log_frame.pack(fill="both", expand=True)
        self.log_text = ScrolledText(log_frame, height=16, state="disabled", wrap="word", font=("Consolas", 10))
        self.log_text.pack(fill="both", expand=True)

    def _select_folder(self) -> None:
        path = filedialog.askdirectory(title="选择Excel文件夹")
        if path:
            self.folder.set(path)

    def _drop_folder(self, event: Any) -> None:
        paths = self.root.tk.splitlist(event.data)
        if paths:
            path = os.path.normpath(paths[0])
            if Path(path).is_dir():
                self.folder.set(path)
            else:
                self._log("WARN", "拖入的对象不是文件夹")

    @staticmethod
    def _parse_int(value: str, field: str, allow_auto: bool = False) -> int:
        if allow_auto and value.strip() in {"", "自动"}:
            return 0
        try:
            number = int(value.strip())
        except ValueError as exc:
            raise ValueError(f"{field}必须是整数") from exc
        if number < 1:
            raise ValueError(f"{field}必须大于等于1")
        return number

    def _start_merge(self) -> None:
        if self.worker and self.worker.thread.is_alive():
            return
        try:
            folder = self.folder.get().strip()
            if not folder:
                raise ValueError("请先选择文件夹")
            options = MergeOptions(
                auto_header=self.auto_header.get(),
                header_row=self._parse_int(self.header_row.get(), "表头行"),
                data_start_row=self._parse_int(self.data_start.get(), "数据开始行", True),
                all_sheets=self.sheet_mode.get() == "all",
                keep_style=self.keep_style.get(),
                keep_validation=self.keep_validation.get(),
                expand_validation=self.expand_validation.get(),
                keep_formula=self.keep_formula.get(),
            )
        except ValueError as exc:
            messagebox.showwarning("输入有误", str(exc))
            return
        self.start_button.state(["disabled"])
        self.progress["value"] = 0
        self.status.set("正在合并…")
        self._log("INFO", f"开始扫描：{folder}")
        self.worker = MergeWorker(WorkerRequest(folder, options), self.queue)
        self.worker.start()

    def _poll_queue(self) -> None:
        try:
            while True:
                event = self.queue.get_nowait()
                if event.get("type") == "log":
                    self._log(str(event.get("level", "INFO")), str(event.get("message", "")))
                elif event.get("type") == "progress":
                    self.progress["value"] = event.get("value", 0)
                    self.status.set(f"正在处理：{event.get('message', '')}")
                elif event.get("type") == "done":
                    result = event["result"]
                    self.start_button.state(["!disabled"])
                    self.status.set("已完成")
                    messagebox.showinfo("完成", f"Excel合并完成！\n\n输出文件：\n{result.output_path}")
                elif event.get("type") == "error":
                    self.start_button.state(["!disabled"])
                    self.status.set("失败")
                    self._log("ERROR", str(event.get("message", "未知错误")))
                    messagebox.showerror("合并失败", str(event.get("message", "未知错误")))
        except queue.Empty:
            pass
        self.root.after(100, self._poll_queue)

    def _log(self, level: str, message: str) -> None:
        self.log_text.configure(state="normal")
        self.log_text.insert("end", f"[{level} {datetime.now():%H:%M:%S}] {message}\n")
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    def _clear_log(self) -> None:
        self.log_text.configure(state="normal")
        self.log_text.delete("1.0", "end")
        self.log_text.configure(state="disabled")

    def run(self) -> None:
        self.root.mainloop()
