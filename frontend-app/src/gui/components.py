# -*- coding: utf-8 -*-
"""
Custom Components — 自定义可复用 UI 组件
=========================================
基于 customtkinter 构建的高品质组件库。
遵循设计令牌系统，保持视觉一致性。
"""

import customtkinter as ctk
from datetime import datetime

from .theme import COLORS, FONTS, SPACING, CORNER_RADIUS


# ╔══════════════════════════════════════════════════════════════╗
# ║  SectionFrame — 带标题的分区面板                                ║
# ╚══════════════════════════════════════════════════════════════╝

class SectionFrame(ctk.CTkFrame):
    """
    带标题的分区卡片面板

    视觉层级：背景层上的内容层卡片
    """

    def __init__(self, master, title: str, icon: str = "", **kwargs):
        super().__init__(
            master,
            fg_color=COLORS["bg_tertiary"],
            corner_radius=CORNER_RADIUS["lg"],
            border_width=1,
            border_color=COLORS["border"],
            **kwargs,
        )

        # 内边距容器
        self._content = ctk.CTkFrame(self, fg_color=COLORS["bg_tertiary"])
        self._content.pack(
            fill="x",
            padx=SPACING["xl"],
            pady=(SPACING["lg"], SPACING["xl"]),
        )

        # 标题行
        title_frame = ctk.CTkFrame(self._content, fg_color=COLORS["bg_tertiary"])
        title_frame.pack(fill="x", pady=(0, SPACING["md"]))

        title_text = f"{icon}  {title}" if icon else title
        ctk.CTkLabel(
            title_frame,
            text=title_text,
            font=FONTS["heading"],
            text_color=COLORS["text_primary"],
            anchor="w",
        ).pack(side="left")

        # 标题下分隔线
        ctk.CTkFrame(
            self._content,
            height=1,
            fg_color=COLORS["border"],
        ).pack(fill="x", pady=(0, SPACING["lg"]))

    @property
    def content(self) -> ctk.CTkFrame:
        """返回内容区域，子组件应添加到此处"""
        return self._content


# ╔══════════════════════════════════════════════════════════════╗
# ║  FilePathSelector — 路径选择组件                                ║
# ╚══════════════════════════════════════════════════════════════╝

class FilePathSelector(ctk.CTkFrame):
    """
    文件/文件夹路径选择组件

    包含：路径输入框 + 浏览按钮
    支持：手动输入 + 对话框选择
    """

    def __init__(
        self,
        master,
        label: str = "路径",
        placeholder: str = "请输入或选择路径...",
        browse_text: str = "浏览",
        browse_command=None,
        on_change=None,
        **kwargs,
    ):
        super().__init__(master, fg_color=COLORS["bg_tertiary"], **kwargs)

        self._on_change = on_change

        # 标签
        ctk.CTkLabel(
            self,
            text=label,
            font=FONTS["label"],
            text_color=COLORS["text_secondary"],
            anchor="w",
        ).pack(fill="x", pady=(0, SPACING["xs"]))

        # 输入行容器
        row = ctk.CTkFrame(self, fg_color=COLORS["bg_tertiary"])
        row.pack(fill="x")

        # 路径输入框
        self._entry = ctk.CTkEntry(
            row,
            placeholder_text=placeholder,
            font=FONTS["input"],
            height=40,
            corner_radius=CORNER_RADIUS["md"],
            fg_color=COLORS["surface"],
            border_color=COLORS["border"],
            text_color=COLORS["text_primary"],
            placeholder_text_color=COLORS["text_muted"],
        )
        self._entry.pack(side="left", fill="x", expand=True, padx=(0, SPACING["sm"]))

        if self._on_change:
            self._entry.bind("<KeyRelease>", lambda e: self._on_change())

        # 浏览按钮
        self._browse_btn = ctk.CTkButton(
            row,
            text=browse_text,
            font=FONTS["button_sm"],
            width=80,
            height=40,
            corner_radius=CORNER_RADIUS["md"],
            fg_color=COLORS["surface"],
            hover_color=COLORS["surface_hover"],
            border_width=1,
            border_color=COLORS["border"],
            text_color=COLORS["text_primary"],
            command=browse_command,
        )
        self._browse_btn.pack(side="right")

    def get(self) -> str:
        """获取当前路径值"""
        return self._entry.get().strip()

    def set(self, value: str):
        """设置路径值"""
        self._entry.delete(0, "end")
        self._entry.insert(0, value)
        if self._on_change:
            self._on_change()

    def set_state(self, state: str):
        """设置组件状态 ('normal' 或 'disabled')"""
        self._entry.configure(state=state)
        self._browse_btn.configure(state=state)


# ╔══════════════════════════════════════════════════════════════╗
# ║  InputField — 通用文本输入组件                                  ║
# ╚══════════════════════════════════════════════════════════════╝

class InputField(ctk.CTkFrame):
    """
    带标签和提示的文本输入组件

    支持验证状态显示（成功/错误边框）
    """

    def __init__(
        self,
        master,
        label: str = "",
        placeholder: str = "",
        hint: str = "",
        on_change=None,
        **kwargs,
    ):
        super().__init__(master, fg_color=COLORS["bg_tertiary"], **kwargs)

        self._on_change = on_change

        # 标签
        if label:
            ctk.CTkLabel(
                self,
                text=label,
                font=FONTS["label"],
                text_color=COLORS["text_secondary"],
                anchor="w",
            ).pack(fill="x", pady=(0, SPACING["xs"]))

        # 输入框
        self._entry = ctk.CTkEntry(
            self,
            placeholder_text=placeholder,
            font=FONTS["input"],
            height=40,
            corner_radius=CORNER_RADIUS["md"],
            fg_color=COLORS["surface"],
            border_color=COLORS["border"],
            text_color=COLORS["text_primary"],
            placeholder_text_color=COLORS["text_muted"],
        )
        self._entry.pack(fill="x")

        if self._on_change:
            self._entry.bind("<KeyRelease>", lambda e: self._on_change())

        # 提示文字
        if hint:
            self._hint_label = ctk.CTkLabel(
                self,
                text=hint,
                font=FONTS["caption"],
                text_color=COLORS["text_muted"],
                anchor="w",
            )
            self._hint_label.pack(fill="x", pady=(SPACING["xs"], 0))
        else:
            self._hint_label = None

        # 验证消息
        self._validation_label = ctk.CTkLabel(
            self,
            text="",
            font=FONTS["caption"],
            anchor="w",
        )

    def get(self) -> str:
        """获取输入值"""
        return self._entry.get().strip()

    def set(self, value: str):
        """设置输入值"""
        self._entry.delete(0, "end")
        self._entry.insert(0, value)

    def set_state(self, state: str):
        """设置组件状态"""
        self._entry.configure(state=state)

    def show_validation(self, valid: bool, message: str = ""):
        """显示验证结果"""
        if valid:
            self._entry.configure(border_color=COLORS["success"])
            self._validation_label.configure(
                text=f"\u2714 {message}" if message else "",
                text_color=COLORS["success"],
            )
        else:
            self._entry.configure(border_color=COLORS["error"])
            self._validation_label.configure(
                text=f"\u2718 {message}" if message else "",
                text_color=COLORS["error"],
            )

        if message:
            self._validation_label.pack(fill="x", pady=(SPACING["xs"], 0))
        else:
            self._validation_label.pack_forget()

    def clear_validation(self):
        """清除验证状态"""
        self._entry.configure(border_color=COLORS["border"])
        self._validation_label.pack_forget()


# ╔══════════════════════════════════════════════════════════════╗
# ║  LogPanel — 日志显示面板                                       ║
# ╚══════════════════════════════════════════════════════════════╝

class LogPanel(ctk.CTkFrame):
    """
    可滚动的日志显示面板

    支持不同级别的日志着色（info / warning / error / success）
    """

    LOG_COLORS = {
        "info": COLORS["text_secondary"],
        "warning": COLORS["warning"],
        "error": COLORS["error"],
        "success": COLORS["success"],
        "debug": COLORS["text_muted"],
    }

    def __init__(self, master, **kwargs):
        super().__init__(
            master,
            fg_color=COLORS["bg_primary"],
            corner_radius=CORNER_RADIUS["lg"],
            border_width=1,
            border_color=COLORS["border"],
            **kwargs,
        )

        # 标题栏
        header = ctk.CTkFrame(self, fg_color=COLORS["bg_primary"])
        header.pack(fill="x", padx=SPACING["lg"], pady=(SPACING["md"], 0))

        ctk.CTkLabel(
            header,
            text="运行日志",
            font=FONTS["label"],
            text_color=COLORS["text_secondary"],
            anchor="w",
        ).pack(side="left")

        # 清除按钮
        self._clear_btn = ctk.CTkButton(
            header,
            text="清除",
            font=FONTS["caption"],
            width=50,
            height=24,
            corner_radius=CORNER_RADIUS["sm"],
            fg_color="transparent",
            hover_color=COLORS["surface"],
            text_color=COLORS["text_muted"],
            command=self.clear,
        )
        self._clear_btn.pack(side="right")

        # 文本显示区域
        self._textbox = ctk.CTkTextbox(
            self,
            font=FONTS["mono"],
            fg_color=COLORS["bg_primary"],
            text_color=COLORS["text_secondary"],
            corner_radius=0,
            border_width=0,
            wrap="word",
            state="disabled",
            height=160,
        )
        self._textbox.pack(
            fill="both",
            expand=True,
            padx=SPACING["md"],
            pady=(SPACING["sm"], SPACING["md"]),
        )

    def append(self, level: str, message: str):
        """
        添加一条日志记录

        Args:
            level: 日志级别 (info/warning/error/success)
            message: 日志消息
        """
        timestamp = datetime.now().strftime("%H:%M:%S")
        level_icon = {
            "info": "\u25CF",
            "warning": "\u25B2",
            "error": "\u2718",
            "success": "\u2714",
            "debug": "\u25CB",
        }.get(level, "\u25CF")

        log_line = f"  [{timestamp}] {level_icon} {message}\n"

        self._textbox.configure(state="normal")
        self._textbox.insert("end", log_line)
        self._textbox.configure(state="disabled")
        self._textbox.see("end")

    def clear(self):
        """清除所有日志"""
        self._textbox.configure(state="normal")
        self._textbox.delete("1.0", "end")
        self._textbox.configure(state="disabled")


# ╔══════════════════════════════════════════════════════════════╗
# ║  StatusBar — 状态栏                                           ║
# ╚══════════════════════════════════════════════════════════════╝

class StatusBar(ctk.CTkFrame):
    """
    底部状态栏

    显示当前状态信息和文件统计
    """

    def __init__(self, master, **kwargs):
        super().__init__(
            master,
            fg_color=COLORS["bg_secondary"],
            height=32,
            corner_radius=0,
            **kwargs,
        )
        self.pack_propagate(False)

        # 左侧状态文字
        self._status_label = ctk.CTkLabel(
            self,
            text="\u25CF 就绪",
            font=FONTS["status"],
            text_color=COLORS["text_muted"],
            anchor="w",
        )
        self._status_label.pack(
            side="left",
            padx=SPACING["lg"],
        )

        # 右侧信息文字
        self._info_label = ctk.CTkLabel(
            self,
            text="",
            font=FONTS["status"],
            text_color=COLORS["text_muted"],
            anchor="e",
        )
        self._info_label.pack(
            side="right",
            padx=SPACING["lg"],
        )

    def set_status(self, text: str, level: str = "info"):
        """设置状态文字"""
        icon = {
            "info": "\u25CF",
            "success": "\u2714",
            "warning": "\u25B2",
            "error": "\u2718",
            "loading": "\u25D4",
        }.get(level, "\u25CF")

        color = {
            "info": COLORS["text_muted"],
            "success": COLORS["success"],
            "warning": COLORS["warning"],
            "error": COLORS["error"],
            "loading": COLORS["accent"],
        }.get(level, COLORS["text_muted"])

        self._status_label.configure(
            text=f"{icon} {text}",
            text_color=color,
        )

    def set_info(self, text: str):
        """设置右侧信息文字"""
        self._info_label.configure(text=text)


# ╔══════════════════════════════════════════════════════════════╗
# ║  ProgressSection — 进度显示区域                                 ║
# ╚══════════════════════════════════════════════════════════════╝

class ProgressSection(ctk.CTkFrame):
    """
    进度显示组件

    包含：进度条 + 百分比 + 当前操作描述
    """

    def __init__(self, master, **kwargs):
        super().__init__(master, fg_color=COLORS["bg_primary"], **kwargs)

        # 进度信息行
        info_row = ctk.CTkFrame(self, fg_color=COLORS["bg_primary"])
        info_row.pack(fill="x", pady=(0, SPACING["xs"]))

        self._desc_label = ctk.CTkLabel(
            info_row,
            text="等待开始...",
            font=FONTS["body_sm"],
            text_color=COLORS["text_secondary"],
            anchor="w",
        )
        self._desc_label.pack(side="left")

        self._pct_label = ctk.CTkLabel(
            info_row,
            text="0%",
            font=FONTS["body_sm"],
            text_color=COLORS["accent"],
            anchor="e",
        )
        self._pct_label.pack(side="right")

        # 进度条
        self._progress_bar = ctk.CTkProgressBar(
            self,
            height=8,
            corner_radius=CORNER_RADIUS["sm"],
            fg_color=COLORS["progress_bg"],
            progress_color=COLORS["progress_fill"],
        )
        self._progress_bar.pack(fill="x")
        self._progress_bar.set(0)

    def update_progress(self, current: int, total: int, message: str = ""):
        """
        更新进度

        Args:
            current: 当前值
            total: 总值
            message: 当前操作描述
        """
        if total <= 0:
            return

        pct = min(current / total, 1.0)
        self._progress_bar.set(pct)
        self._pct_label.configure(text=f"{int(pct * 100)}%")

        if message:
            self._desc_label.configure(text=message)

        # 完成时变色
        if pct >= 1.0:
            self._progress_bar.configure(
                progress_color=COLORS["progress_complete"]
            )
            self._pct_label.configure(text_color=COLORS["success"])
        else:
            self._progress_bar.configure(
                progress_color=COLORS["progress_fill"]
            )
            self._pct_label.configure(text_color=COLORS["accent"])

    def reset(self):
        """重置进度"""
        self._progress_bar.set(0)
        self._progress_bar.configure(progress_color=COLORS["progress_fill"])
        self._pct_label.configure(text="0%", text_color=COLORS["accent"])
        self._desc_label.configure(text="等待开始...")
