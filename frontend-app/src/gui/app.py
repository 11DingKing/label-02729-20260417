# -*- coding: utf-8 -*-
"""
Main Application Window — 主应用窗口
=======================================
Excel 文件批量合并工具的图形用户界面。
基于 customtkinter 构建，采用深色专业主题。
"""

import os
import threading
import customtkinter as ctk
from tkinter import filedialog, messagebox

from .theme import COLORS, FONTS, SPACING, CORNER_RADIUS, WINDOW
from .components import (
    SectionFrame,
    FilePathSelector,
    InputField,
    LogPanel,
    StatusBar,
    ProgressSection,
)
from ..core.merger import ExcelMerger, MergeResult
from ..core.validator import InputValidator
from ..utils.file_utils import (
    count_excel_files,
    get_default_output_path,
    get_file_size_str,
)


class ExcelMergerApp(ctk.CTk):
    """
    Excel 文件批量合并工具 — 主窗口

    布局结构：
    ┌─────────────────────────────────────────┐
    │  Header (标题 + 简述)                    │
    ├─────────────────────────────────────────┤
    │  Section 1: 文件夹选择                   │
    ├─────────────────────────────────────────┤
    │  Section 2: 合并设置（工作表名称）        │
    ├─────────────────────────────────────────┤
    │  Section 3: 输出设置（保存路径）          │
    ├─────────────────────────────────────────┤
    │  Action Bar (合并按钮)                   │
    ├─────────────────────────────────────────┤
    │  Progress (进度条)                       │
    ├─────────────────────────────────────────┤
    │  Log Panel (运行日志)                    │
    ├─────────────────────────────────────────┤
    │  Status Bar                              │
    └─────────────────────────────────────────┘
    """

    def __init__(self):
        super().__init__()

        # ── 初始化核心组件 ──
        self._merger = ExcelMerger()
        self._validator = InputValidator()
        self._is_merging = False

        # ── 窗口配置 ──
        self._setup_window()

        # ── 构建 UI ──
        self._build_ui()

        # ── 设置初始状态 ──
        self._update_merge_button_state()

        # ★ 确保窗口可见（解决 macOS 窗口不显示问题）
        self.deiconify()
        self.update()

    # ──────────────────────────────────────────────
    #  窗口配置
    # ──────────────────────────────────────────────

    def _setup_window(self):
        """配置窗口属性"""
        self.title(WINDOW["title"])
        self.geometry(f"{WINDOW['width']}x{WINDOW['height']}")
        self.minsize(WINDOW["min_width"], WINDOW["min_height"])

        # 外观模式
        ctk.set_appearance_mode("dark")
        ctk.set_default_color_theme("blue")

        # 窗口背景色
        self.configure(fg_color=COLORS["bg_primary"])

        # 窗口居中
        self.update_idletasks()
        screen_w = self.winfo_screenwidth()
        screen_h = self.winfo_screenheight()
        x = (screen_w - WINDOW["width"]) // 2
        y = (screen_h - WINDOW["height"]) // 2
        self.geometry(f"+{x}+{y}")

        # 强制窗口显示到前台（跨平台）
        self.lift()
        self.attributes("-topmost", True)
        self.after(100, lambda: self.attributes("-topmost", False))
        self.focus_force()

    # ──────────────────────────────────────────────
    #  UI 构建
    # ──────────────────────────────────────────────

    def _build_ui(self):
        """构建完整的用户界面"""

        # ★ 状态栏必须最先 pack（side="bottom"），否则被主区域挤掉
        self._status_bar = StatusBar(self)
        self._status_bar.pack(fill="x", side="bottom")

        # 主滚动区域 — 使用显式背景色，避免 "transparent" 在旧版 Tk 上渲染失败
        self._main_frame = ctk.CTkScrollableFrame(
            self,
            fg_color=COLORS["bg_primary"],
            scrollbar_button_color=COLORS["surface"],
            scrollbar_button_hover_color=COLORS["surface_hover"],
        )
        self._main_frame.pack(fill="both", expand=True, padx=0, pady=0)

        # 内容容器
        content = ctk.CTkFrame(
            self._main_frame,
            fg_color=COLORS["bg_primary"],
        )
        content.pack(fill="x", padx=SPACING["3xl"], pady=SPACING["xl"])

        # 1. Header
        self._build_header(content)

        # 2. 文件夹选择
        self._build_folder_section(content)

        # 3. 合并设置
        self._build_settings_section(content)

        # 4. 输出设置
        self._build_output_section(content)

        # 5. 操作按钮
        self._build_action_bar(content)

        # 6. 进度条
        self._build_progress_section(content)

        # 7. 日志面板
        self._build_log_panel(content)

    def _build_header(self, parent):
        """构建标题区域"""
        header = ctk.CTkFrame(parent, fg_color=COLORS["bg_primary"])
        header.pack(fill="x", pady=(0, SPACING["2xl"]))

        # 主标题
        ctk.CTkLabel(
            header,
            text="Excel 文件批量合并工具",
            font=FONTS["title"],
            text_color=COLORS["text_primary"],
            anchor="w",
        ).pack(fill="x")

        # 副标题
        ctk.CTkLabel(
            header,
            text="选择文件夹，指定工作表，一键合并所有 Excel 数据",
            font=FONTS["body"],
            text_color=COLORS["text_muted"],
            anchor="w",
        ).pack(fill="x", pady=(SPACING["xs"], 0))

        # 分隔渐变线
        gradient_line = ctk.CTkFrame(
            header,
            height=2,
            fg_color=COLORS["accent"],
        )
        gradient_line.pack(fill="x", pady=(SPACING["lg"], 0))

    def _build_folder_section(self, parent):
        """构建文件夹选择区域"""
        section = SectionFrame(parent, title="文件夹选择", icon="\u25A3")
        section.pack(fill="x", pady=(0, SPACING["lg"]))

        self._folder_selector = FilePathSelector(
            section.content,
            label="Excel 文件所在文件夹",
            placeholder="请输入文件夹路径或点击浏览选择...",
            browse_text="浏览...",
            browse_command=self._browse_folder,
            on_change=self._on_folder_changed,
        )
        self._folder_selector.pack(fill="x")

        # 文件夹信息标签
        self._folder_info = ctk.CTkLabel(
            section.content,
            text="",
            font=FONTS["caption"],
            text_color=COLORS["text_muted"],
            anchor="w",
        )
        self._folder_info.pack(fill="x", pady=(SPACING["sm"], 0))

    def _build_settings_section(self, parent):
        """构建合并设置区域"""
        section = SectionFrame(parent, title="合并设置", icon="\u25C6")
        section.pack(fill="x", pady=(0, SPACING["lg"]))

        self._sheet_input = InputField(
            section.content,
            label="工作表名称",
            placeholder="例如: Sheet1、数据汇总...",
            hint="请输入要合并的 Excel 工作表名称（区分大小写）",
            on_change=self._on_input_changed,
        )
        self._sheet_input.pack(fill="x")

    def _build_output_section(self, parent):
        """构建输出设置区域"""
        section = SectionFrame(parent, title="输出设置", icon="\u25C9")
        section.pack(fill="x", pady=(0, SPACING["lg"]))

        self._output_selector = FilePathSelector(
            section.content,
            label="合并结果保存路径",
            placeholder="选择输出文件保存位置...",
            browse_text="另存为...",
            browse_command=self._browse_output,
            on_change=self._on_input_changed,
        )
        self._output_selector.pack(fill="x")

    def _build_action_bar(self, parent):
        """构建操作按钮区域"""
        action_frame = ctk.CTkFrame(parent, fg_color=COLORS["bg_primary"])
        action_frame.pack(fill="x", pady=(0, SPACING["lg"]))

        # 合并按钮
        self._merge_btn = ctk.CTkButton(
            action_frame,
            text="\u279C  开始合并",
            font=FONTS["button"],
            height=48,
            corner_radius=CORNER_RADIUS["lg"],
            fg_color=COLORS["accent"],
            hover_color=COLORS["accent_hover"],
            text_color="#ffffff",
            command=self._on_merge_clicked,
        )
        self._merge_btn.pack(fill="x")

        # 取消按钮（初始隐藏）
        self._cancel_btn = ctk.CTkButton(
            action_frame,
            text="\u2718  取消合并",
            font=FONTS["button"],
            height=48,
            corner_radius=CORNER_RADIUS["lg"],
            fg_color=COLORS["error"],
            hover_color="#ff8080",
            text_color="#ffffff",
            command=self._on_cancel_clicked,
        )
        # 初始不显示

    def _build_progress_section(self, parent):
        """构建进度显示区域"""
        self._progress = ProgressSection(parent)
        self._progress.pack(fill="x", pady=(0, SPACING["lg"]))

    def _build_log_panel(self, parent):
        """构建日志面板"""
        self._log_panel = LogPanel(parent)
        self._log_panel.pack(fill="x", pady=(0, SPACING["lg"]))

    # ──────────────────────────────────────────────
    #  事件处理
    # ──────────────────────────────────────────────

    def _browse_folder(self):
        """打开文件夹选择对话框"""
        folder = filedialog.askdirectory(
            title="选择包含 Excel 文件的文件夹",
            mustexist=True,
        )
        if folder:
            self._folder_selector.set(folder)
            self._on_folder_changed()

    def _browse_output(self):
        """打开文件保存对话框"""
        # 自动生成推荐文件名
        initial_dir = ""
        initial_file = "合并结果.xlsx"

        folder_path = self._folder_selector.get()
        sheet_name = self._sheet_input.get()

        if folder_path and os.path.isdir(folder_path):
            initial_dir = os.path.dirname(os.path.normpath(folder_path))
            if sheet_name:
                from ..utils.file_utils import generate_output_filename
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
            self._output_selector.set(filepath)

    def _on_folder_changed(self):
        """文件夹路径变更时触发"""
        folder_path = self._folder_selector.get()

        if folder_path and os.path.isdir(folder_path):
            file_count = count_excel_files(folder_path)
            if file_count > 0:
                self._folder_info.configure(
                    text=f"\u2714 找到 {file_count} 个 Excel 文件",
                    text_color=COLORS["success"],
                )
            else:
                self._folder_info.configure(
                    text="\u2718 该文件夹中没有 Excel 文件",
                    text_color=COLORS["error"],
                )
        elif folder_path:
            self._folder_info.configure(
                text="\u2718 路径不存在",
                text_color=COLORS["error"],
            )
        else:
            self._folder_info.configure(text="")

        self._update_merge_button_state()

    def _on_input_changed(self):
        """任何输入变更时触发"""
        self._update_merge_button_state()

    def _update_merge_button_state(self):
        """更新合并按钮的可用状态"""
        if self._is_merging:
            return

        folder_path = self._folder_selector.get()
        sheet_name = self._sheet_input.get()
        output_path = self._output_selector.get()

        # 基础条件检查
        can_merge = bool(folder_path and sheet_name and output_path)

        if can_merge:
            self._merge_btn.configure(
                state="normal",
                fg_color=COLORS["accent"],
            )
        else:
            self._merge_btn.configure(
                state="disabled",
                fg_color=COLORS["surface"],
            )

    # ──────────────────────────────────────────────
    #  合并操作
    # ──────────────────────────────────────────────

    def _on_merge_clicked(self):
        """点击合并按钮"""
        if self._is_merging:
            return

        # 获取输入值
        folder_path = self._folder_selector.get()
        sheet_name = self._sheet_input.get()
        output_path = self._output_selector.get()

        # ── 输入验证 ──
        # 验证文件夹路径
        folder_result = self._validator.validate_folder_path(folder_path)
        if not folder_result.valid:
            messagebox.showerror("输入错误", folder_result.message)
            self._log_panel.append("error", folder_result.message)
            return

        # 验证工作表名称
        sheet_result = self._validator.validate_sheet_name(sheet_name)
        if not sheet_result.valid:
            messagebox.showerror("输入错误", sheet_result.message)
            self._sheet_input.show_validation(False, sheet_result.message)
            self._log_panel.append("error", sheet_result.message)
            return

        self._sheet_input.clear_validation()

        # 验证输出路径
        output_result = self._validator.validate_output_path(output_path)
        if not output_result.valid:
            messagebox.showerror("输入错误", output_result.message)
            self._log_panel.append("error", output_result.message)
            return

        # 如果输出文件已存在，确认覆盖
        if os.path.exists(output_path):
            confirm = messagebox.askyesno(
                "文件已存在",
                f"文件 {os.path.basename(output_path)} 已存在。\n是否覆盖？",
            )
            if not confirm:
                return

        # ── 开始合并 ──
        self._start_merge(folder_path, sheet_name, output_path)

    def _start_merge(self, folder_path: str, sheet_name: str, output_path: str):
        """启动合并操作（异步线程）"""
        self._is_merging = True
        self._merger.reset()

        # UI 状态切换
        self._set_ui_merging(True)
        self._log_panel.clear()
        self._progress.reset()

        self._log_panel.append("info", "=" * 50)
        self._log_panel.append("info", "开始 Excel 文件批量合并")
        self._log_panel.append("info", f"源文件夹: {folder_path}")
        self._log_panel.append("info", f"工作表: {sheet_name}")
        self._log_panel.append("info", f"输出文件: {output_path}")
        self._log_panel.append("info", "=" * 50)

        self._status_bar.set_status("正在合并...", "loading")

        # 在后台线程执行合并
        merge_thread = threading.Thread(
            target=self._run_merge,
            args=(folder_path, sheet_name, output_path),
            daemon=True,
        )
        merge_thread.start()

    def _run_merge(self, folder_path: str, sheet_name: str, output_path: str):
        """
        在后台线程中执行合并操作

        通过 after() 回调更新 UI，保证线程安全
        """
        def progress_callback(current, total, message):
            self.after(0, self._progress.update_progress, current, total, message)

        def log_callback(level, message):
            self.after(0, self._log_panel.append, level, message)

        result = self._merger.merge(
            folder_path=folder_path,
            sheet_name=sheet_name,
            output_path=output_path,
            progress_callback=progress_callback,
            log_callback=log_callback,
        )

        # 在主线程中处理结果
        self.after(0, self._on_merge_complete, result)

    def _on_merge_complete(self, result: MergeResult):
        """合并完成回调（主线程）"""
        self._is_merging = False
        self._set_ui_merging(False)

        if result.success:
            self._status_bar.set_status(
                f"合并完成 — {result.merged_files} 个文件, {result.total_rows} 行",
                "success",
            )
            self._status_bar.set_info(
                f"输出: {os.path.basename(result.output_path)}"
            )

            # 显示警告（如有）
            if result.warnings:
                self._log_panel.append("warning", f"共 {len(result.warnings)} 条警告")

            if result.skipped_files:
                self._log_panel.append(
                    "warning",
                    f"跳过 {len(result.skipped_files)} 个文件",
                )

            # 成功提示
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
            self._status_bar.set_status("合并失败", "error")
            self._log_panel.append("error", f"合并失败: {result.error_message}")

            messagebox.showerror(
                "合并失败",
                result.error_message,
            )

    def _on_cancel_clicked(self):
        """点击取消按钮"""
        if self._is_merging:
            confirm = messagebox.askyesno(
                "确认取消",
                "确定要取消当前合并操作吗？",
            )
            if confirm:
                self._merger.cancel()
                self._log_panel.append("warning", "用户请求取消合并...")
                self._status_bar.set_status("正在取消...", "warning")

    def _set_ui_merging(self, merging: bool):
        """切换 UI 到合并/空闲状态"""
        if merging:
            # 禁用输入
            self._folder_selector.set_state("disabled")
            self._sheet_input.set_state("disabled")
            self._output_selector.set_state("disabled")

            # 切换按钮
            self._merge_btn.pack_forget()
            self._cancel_btn.pack(fill="x")
        else:
            # 恢复输入
            self._folder_selector.set_state("normal")
            self._sheet_input.set_state("normal")
            self._output_selector.set_state("normal")

            # 切换按钮
            self._cancel_btn.pack_forget()
            self._merge_btn.pack(fill="x")
            self._update_merge_button_state()

    @staticmethod
    def _open_file_location(filepath: str):
        """在文件管理器中打开文件所在目录"""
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
