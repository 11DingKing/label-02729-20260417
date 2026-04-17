# -*- coding: utf-8 -*-
"""
Excel 文件批量合并工具 — 原生 Tkinter 版本
========================================
兼容 Tk 8.5+，在旧版 macOS 系统上也能正常显示
"""

import os
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from ..core.merger import ExcelMerger, MergeResult
from ..core.validator import InputValidator
from ..utils.file_utils import (
    count_excel_files,
    generate_output_filename,
)


class ExcelMergerAppNative:
    """
    Excel 文件批量合并工具 — 主窗口 (原生 Tkinter)
    """

    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("Excel 文件批量合并工具")
        self.root.geometry("700x600")
        self.root.minsize(600, 500)

        # 核心组件
        self._merger = ExcelMerger()
        self._validator = InputValidator()
        self._is_merging = False

        # 配置样式
        self._setup_style()

        # 构建 UI
        self._build_ui()

        # 初始状态
        self._update_merge_button_state()

        # 窗口居中
        self._center_window()

    def _setup_style(self):
        """配置 ttk 样式"""
        style = ttk.Style()
        style.theme_use("clam")  # 使用 clam 主题，比 default 更现代

        # 按钮样式
        style.configure(
            "Accent.TButton",
            font=("PingFang SC", 12, "bold"),
            padding=(20, 10),
        )
        style.configure(
            "TLabel",
            font=("PingFang SC", 12),
        )
        style.configure(
            "TEntry",
            font=("PingFang SC", 12),
        )
        style.configure(
            "Header.TLabel",
            font=("PingFang SC", 20, "bold"),
        )
        style.configure(
            "Section.TLabelframe.Label",
            font=("PingFang SC", 12, "bold"),
        )

    def _center_window(self):
        """窗口居中"""
        self.root.update_idletasks()
        w = self.root.winfo_width()
        h = self.root.winfo_height()
        sw = self.root.winfo_screenwidth()
        sh = self.root.winfo_screenheight()
        x = (sw - w) // 2
        y = (sh - h) // 2
        self.root.geometry(f"+{x}+{y}")

        # macOS: 强制窗口到前台
        self.root.lift()
        self.root.attributes("-topmost", True)
        self.root.after(100, lambda: self.root.attributes("-topmost", False))
        self.root.focus_force()

    def _build_ui(self):
        """构建用户界面"""
        # 主容器
        main_frame = ttk.Frame(self.root, padding=20)
        main_frame.pack(fill="both", expand=True)

        # 1. 标题
        header = ttk.Label(
            main_frame,
            text="Excel 文件批量合并工具",
            style="Header.TLabel",
        )
        header.pack(anchor="w", pady=(0, 5))

        subtitle = ttk.Label(
            main_frame,
            text="选择文件夹，指定工作表，一键合并所有 Excel 数据",
            foreground="gray",
        )
        subtitle.pack(anchor="w", pady=(0, 20))

        ttk.Separator(main_frame, orient="horizontal").pack(fill="x", pady=(0, 20))

        # 2. 文件夹选择
        folder_frame = ttk.LabelFrame(main_frame, text="📁 文件夹选择", padding=15)
        folder_frame.pack(fill="x", pady=(0, 15))

        folder_row = ttk.Frame(folder_frame)
        folder_row.pack(fill="x")

        self._folder_var = tk.StringVar()
        self._folder_entry = ttk.Entry(
            folder_row, textvariable=self._folder_var, width=50
        )
        self._folder_entry.pack(side="left", fill="x", expand=True, padx=(0, 10))
        self._folder_var.trace_add("write", lambda *_: self._on_folder_changed())

        browse_btn = ttk.Button(
            folder_row, text="浏览...", command=self._browse_folder
        )
        browse_btn.pack(side="right")

        self._folder_info = ttk.Label(folder_frame, text="", foreground="gray")
        self._folder_info.pack(anchor="w", pady=(10, 0))

        # 3. 合并设置
        settings_frame = ttk.LabelFrame(main_frame, text="⚙️ 合并设置", padding=15)
        settings_frame.pack(fill="x", pady=(0, 15))

        ttk.Label(settings_frame, text="工作表名称:").pack(anchor="w")

        self._sheet_var = tk.StringVar()
        self._sheet_entry = ttk.Entry(
            settings_frame, textvariable=self._sheet_var, width=30
        )
        self._sheet_entry.pack(anchor="w", pady=(5, 0))
        self._sheet_var.trace_add("write", lambda *_: self._on_input_changed())

        ttk.Label(
            settings_frame,
            text="提示: 请输入要合并的 Excel 工作表名称（区分大小写）",
            foreground="gray",
            font=("PingFang SC", 10),
        ).pack(anchor="w", pady=(5, 0))

        # 4. 输出设置
        output_frame = ttk.LabelFrame(main_frame, text="💾 输出设置", padding=15)
        output_frame.pack(fill="x", pady=(0, 15))

        output_row = ttk.Frame(output_frame)
        output_row.pack(fill="x")

        self._output_var = tk.StringVar()
        self._output_entry = ttk.Entry(
            output_row, textvariable=self._output_var, width=50
        )
        self._output_entry.pack(side="left", fill="x", expand=True, padx=(0, 10))
        self._output_var.trace_add("write", lambda *_: self._on_input_changed())

        output_btn = ttk.Button(
            output_row, text="另存为...", command=self._browse_output
        )
        output_btn.pack(side="right")

        # 5. 操作按钮
        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(fill="x", pady=(10, 15))

        self._merge_btn = ttk.Button(
            btn_frame,
            text="▶ 开始合并",
            style="Accent.TButton",
            command=self._on_merge_clicked,
        )
        self._merge_btn.pack(fill="x")

        self._cancel_btn = ttk.Button(
            btn_frame,
            text="✖ 取消合并",
            command=self._on_cancel_clicked,
        )
        # 初始隐藏

        # 6. 进度条
        progress_frame = ttk.Frame(main_frame)
        progress_frame.pack(fill="x", pady=(0, 10))

        self._progress_label = ttk.Label(progress_frame, text="")
        self._progress_label.pack(anchor="w")

        self._progress_bar = ttk.Progressbar(
            progress_frame, mode="determinate", length=400
        )
        self._progress_bar.pack(fill="x", pady=(5, 0))

        # 7. 日志区域
        log_frame = ttk.LabelFrame(main_frame, text="📋 运行日志", padding=10)
        log_frame.pack(fill="both", expand=True)

        # 日志文本框 + 滚动条
        log_scroll = ttk.Scrollbar(log_frame)
        log_scroll.pack(side="right", fill="y")

        self._log_text = tk.Text(
            log_frame,
            height=8,
            wrap="word",
            font=("Menlo", 11),
            yscrollcommand=log_scroll.set,
        )
        self._log_text.pack(fill="both", expand=True)
        log_scroll.config(command=self._log_text.yview)

        # 配置日志颜色标签
        self._log_text.tag_configure("info", foreground="#333333")
        self._log_text.tag_configure("success", foreground="#228B22")
        self._log_text.tag_configure("warning", foreground="#FF8C00")
        self._log_text.tag_configure("error", foreground="#DC143C")

        # 8. 状态栏
        self._status_var = tk.StringVar(value="就绪")
        status_bar = ttk.Label(
            self.root,
            textvariable=self._status_var,
            relief="sunken",
            anchor="w",
            padding=(10, 5),
        )
        status_bar.pack(fill="x", side="bottom")

    # ────────────────────────────────────────
    #  事件处理
    # ────────────────────────────────────────

    def _browse_folder(self):
        """打开文件夹选择对话框"""
        folder = filedialog.askdirectory(
            title="选择包含 Excel 文件的文件夹",
            mustexist=True,
        )
        if folder:
            self._folder_var.set(folder)

    def _browse_output(self):
        """打开文件保存对话框"""
        initial_dir = ""
        initial_file = "合并结果.xlsx"

        folder_path = self._folder_var.get()
        sheet_name = self._sheet_var.get()

        if folder_path and os.path.isdir(folder_path):
            initial_dir = os.path.dirname(os.path.normpath(folder_path))
            if sheet_name:
                initial_file = generate_output_filename(folder_path, sheet_name)

        filepath = filedialog.asksaveasfilename(
            title="选择合并结果保存位置",
            initialdir=initial_dir,
            initialfile=initial_file,
            defaultextension=".xlsx",
            filetypes=[
                ("Excel 工作簿", "*.xlsx"),
                ("所有文件", "*.*"),
            ],
        )
        if filepath:
            self._output_var.set(filepath)

    def _on_folder_changed(self):
        """文件夹路径变更"""
        folder_path = self._folder_var.get()

        if folder_path and os.path.isdir(folder_path):
            file_count = count_excel_files(folder_path)
            if file_count > 0:
                self._folder_info.config(
                    text=f"✓ 找到 {file_count} 个 Excel 文件",
                    foreground="#228B22",
                )
            else:
                self._folder_info.config(
                    text="✗ 该文件夹中没有 Excel 文件",
                    foreground="#DC143C",
                )
        elif folder_path:
            self._folder_info.config(
                text="✗ 路径不存在",
                foreground="#DC143C",
            )
        else:
            self._folder_info.config(text="")

        self._update_merge_button_state()

    def _on_input_changed(self):
        """输入变更"""
        self._update_merge_button_state()

    def _update_merge_button_state(self):
        """更新合并按钮状态"""
        if self._is_merging:
            return

        folder = self._folder_var.get()
        sheet = self._sheet_var.get()
        output = self._output_var.get()

        if folder and sheet and output:
            self._merge_btn.state(["!disabled"])
        else:
            self._merge_btn.state(["disabled"])

    # ────────────────────────────────────────
    #  合并操作
    # ────────────────────────────────────────

    def _on_merge_clicked(self):
        """点击合并按钮"""
        if self._is_merging:
            return

        folder_path = self._folder_var.get()
        sheet_name = self._sheet_var.get()
        output_path = self._output_var.get()

        # 验证输入
        folder_result = self._validator.validate_folder_path(folder_path)
        if not folder_result.valid:
            messagebox.showerror("输入错误", folder_result.message)
            self._log("error", folder_result.message)
            return

        sheet_result = self._validator.validate_sheet_name(sheet_name)
        if not sheet_result.valid:
            messagebox.showerror("输入错误", sheet_result.message)
            self._log("error", sheet_result.message)
            return

        output_result = self._validator.validate_output_path(output_path)
        if not output_result.valid:
            messagebox.showerror("输入错误", output_result.message)
            self._log("error", output_result.message)
            return

        # 确认覆盖
        if os.path.exists(output_path):
            confirm = messagebox.askyesno(
                "文件已存在",
                f"文件 {os.path.basename(output_path)} 已存在。\n是否覆盖？",
            )
            if not confirm:
                return

        # 开始合并
        self._start_merge(folder_path, sheet_name, output_path)

    def _start_merge(self, folder_path: str, sheet_name: str, output_path: str):
        """启动合并操作"""
        self._is_merging = True
        self._merger.reset()

        # 切换 UI 状态
        self._set_ui_merging(True)
        self._clear_log()
        self._progress_bar["value"] = 0
        self._progress_label.config(text="")

        self._log("info", "=" * 50)
        self._log("info", "开始 Excel 文件批量合并")
        self._log("info", f"源文件夹: {folder_path}")
        self._log("info", f"工作表: {sheet_name}")
        self._log("info", f"输出文件: {output_path}")
        self._log("info", "=" * 50)

        self._status_var.set("正在合并...")

        # 后台线程执行
        thread = threading.Thread(
            target=self._run_merge,
            args=(folder_path, sheet_name, output_path),
            daemon=True,
        )
        thread.start()

    def _run_merge(self, folder_path: str, sheet_name: str, output_path: str):
        """后台执行合并"""

        def progress_callback(current, total, message):
            self.root.after(0, self._update_progress, current, total, message)

        def log_callback(level, message):
            self.root.after(0, self._log, level, message)

        result = self._merger.merge(
            folder_path=folder_path,
            sheet_name=sheet_name,
            output_path=output_path,
            progress_callback=progress_callback,
            log_callback=log_callback,
        )

        self.root.after(0, self._on_merge_complete, result)

    def _update_progress(self, current: int, total: int, message: str):
        """更新进度"""
        if total > 0:
            percent = (current / total) * 100
            self._progress_bar["value"] = percent
        self._progress_label.config(text=message)

    def _on_merge_complete(self, result: MergeResult):
        """合并完成回调"""
        self._is_merging = False
        self._set_ui_merging(False)

        if result.success:
            self._status_var.set(
                f"合并完成 — {result.merged_files} 个文件, {result.total_rows} 行"
            )
            self._progress_bar["value"] = 100

            if result.warnings:
                self._log("warning", f"共 {len(result.warnings)} 条警告")

            if result.skipped_files:
                self._log("warning", f"跳过 {len(result.skipped_files)} 个文件")

            open_file = messagebox.askyesno(
                "合并完成",
                f"成功合并 {result.merged_files} 个文件，"
                f"共 {result.total_rows} 行数据。\n\n"
                f"输出文件: {result.output_path}\n\n"
                f"是否打开输出文件所在目录？",
            )
            if open_file:
                self._open_file_location(result.output_path)
        else:
            self._status_var.set("合并失败")
            self._log("error", f"合并失败: {result.error_message}")
            messagebox.showerror("合并失败", result.error_message)

    def _on_cancel_clicked(self):
        """点击取消"""
        if self._is_merging:
            confirm = messagebox.askyesno("确认取消", "确定要取消当前合并操作吗？")
            if confirm:
                self._merger.cancel()
                self._log("warning", "用户请求取消合并...")
                self._status_var.set("正在取消...")

    def _set_ui_merging(self, merging: bool):
        """切换 UI 状态"""
        state = "disabled" if merging else "normal"

        self._folder_entry.config(state=state)
        self._sheet_entry.config(state=state)
        self._output_entry.config(state=state)

        if merging:
            self._merge_btn.pack_forget()
            self._cancel_btn.pack(fill="x")
        else:
            self._cancel_btn.pack_forget()
            self._merge_btn.pack(fill="x")
            self._update_merge_button_state()

    # ────────────────────────────────────────
    #  日志
    # ────────────────────────────────────────

    def _log(self, level: str, message: str):
        """添加日志"""
        prefix = {
            "info": "[INFO]",
            "success": "[SUCCESS]",
            "warning": "[WARNING]",
            "error": "[ERROR]",
        }.get(level, "[INFO]")

        self._log_text.insert("end", f"{prefix} {message}\n", level)
        self._log_text.see("end")

    def _clear_log(self):
        """清空日志"""
        self._log_text.delete("1.0", "end")

    @staticmethod
    def _open_file_location(filepath: str):
        """打开文件所在目录"""
        import platform
        import subprocess

        directory = os.path.dirname(filepath)
        system = platform.system()

        try:
            if system == "Darwin":
                subprocess.Popen(["open", "-R", filepath])
            elif system == "Windows":
                subprocess.Popen(["explorer", "/select,", filepath])
            else:
                subprocess.Popen(["xdg-open", directory])
        except Exception:
            pass

    def run(self):
        """运行应用"""
        self.root.mainloop()


def main():
    """入口点"""
    root = tk.Tk()
    app = ExcelMergerAppNative(root)
    app.run()


if __name__ == "__main__":
    main()
