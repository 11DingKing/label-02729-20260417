# -*- coding: utf-8 -*-
"""
Design Tokens — 设计令牌定义
=============================
基于 60-30-10 色彩法则的深色专业主题。
视觉分层：背景层 → 内容层 → 强调层。
"""

import platform
import sys


# ╔══════════════════════════════════════════════════════════════╗
# ║  色彩体系                                                    ║
# ╚══════════════════════════════════════════════════════════════╝

COLORS = {
    # ── 背景层（60%）──
    "bg_primary": "#0f1923",          # 最深背景
    "bg_secondary": "#162130",        # 次级背景
    "bg_tertiary": "#1c2b3a",         # 卡片/面板背景

    # ── 内容层（30%）──
    "surface": "#243447",             # 输入框/交互区域背景
    "surface_hover": "#2a3d52",       # 输入框悬停态
    "surface_active": "#1e3148",      # 输入框激活态
    "border": "#2d4a5e",              # 常规边框
    "border_focus": "#4a9eff",        # 焦点边框

    # ── 强调层（10%）──
    "accent": "#4a9eff",              # 主强调色（亮蓝）
    "accent_hover": "#6db3ff",        # 强调悬停
    "accent_active": "#3584e4",       # 强调按下
    "accent_gradient_start": "#4a9eff",
    "accent_gradient_end": "#7c5cfc",

    # ── 语义色 ──
    "success": "#3dd68c",             # 成功绿
    "success_bg": "#1a3a2a",          # 成功背景
    "warning": "#ffb347",             # 警告橙
    "warning_bg": "#3a2e1a",          # 警告背景
    "error": "#ff6b6b",              # 错误红
    "error_bg": "#3a1a1a",            # 错误背景
    "info": "#69b4ff",               # 信息蓝
    "info_bg": "#1a2a3a",             # 信息背景

    # ── 文本色 ──
    "text_primary": "#e8edf3",        # 主文本（高对比度）
    "text_secondary": "#8da0b8",      # 次级文本
    "text_muted": "#5a7089",          # 弱化文本
    "text_inverse": "#0f1923",        # 反色文本（用于亮色按钮上）
    "text_accent": "#4a9eff",         # 强调文本

    # ── 进度条 ──
    "progress_bg": "#1c2b3a",
    "progress_fill": "#4a9eff",
    "progress_complete": "#3dd68c",
}


# ╔══════════════════════════════════════════════════════════════╗
# ║  字体体系                                                    ║
# ╚══════════════════════════════════════════════════════════════╝

def _get_platform_fonts():
    """根据操作系统获取最佳字体配置"""
    system = platform.system()

    if system == "Darwin":
        # macOS
        ui_font = "PingFang SC"
        mono_font = "JetBrains Mono"
        fallback_mono = "SF Mono"
    elif system == "Windows":
        # Windows
        ui_font = "Microsoft YaHei UI"
        mono_font = "JetBrains Mono"
        fallback_mono = "Cascadia Code"
    else:
        # Linux
        ui_font = "Noto Sans CJK SC"
        mono_font = "JetBrains Mono"
        fallback_mono = "Ubuntu Mono"

    return ui_font, mono_font, fallback_mono


_UI_FONT, _MONO_FONT, _FALLBACK_MONO = _get_platform_fonts()


# 字号阶梯 (px)
FONT_SIZES = {
    "xs": 11,
    "sm": 12,
    "base": 14,
    "lg": 16,
    "xl": 20,
    "2xl": 24,
    "3xl": 30,
}

# 字体配置元组 (family, size, weight)
FONTS = {
    "title":        (_UI_FONT, FONT_SIZES["2xl"], "bold"),
    "subtitle":     (_UI_FONT, FONT_SIZES["lg"], "bold"),
    "heading":      (_UI_FONT, FONT_SIZES["base"], "bold"),
    "body":         (_UI_FONT, FONT_SIZES["base"], "normal"),
    "body_sm":      (_UI_FONT, FONT_SIZES["sm"], "normal"),
    "caption":      (_UI_FONT, FONT_SIZES["xs"], "normal"),
    "button":       (_UI_FONT, FONT_SIZES["base"], "bold"),
    "button_sm":    (_UI_FONT, FONT_SIZES["sm"], "bold"),
    "mono":         (_MONO_FONT, FONT_SIZES["sm"], "normal"),
    "mono_sm":      (_MONO_FONT, FONT_SIZES["xs"], "normal"),
    "input":        (_UI_FONT, FONT_SIZES["base"], "normal"),
    "label":        (_UI_FONT, FONT_SIZES["sm"], "bold"),
    "status":       (_UI_FONT, FONT_SIZES["xs"], "normal"),
}


# ╔══════════════════════════════════════════════════════════════╗
# ║  间距体系 (4px 基准)                                         ║
# ╚══════════════════════════════════════════════════════════════╝

SPACING = {
    "2xs": 2,
    "xs": 4,
    "sm": 8,
    "md": 12,
    "lg": 16,
    "xl": 20,
    "2xl": 24,
    "3xl": 32,
    "4xl": 40,
    "5xl": 48,
}


# ╔══════════════════════════════════════════════════════════════╗
# ║  圆角与阴影                                                  ║
# ╚══════════════════════════════════════════════════════════════╝

CORNER_RADIUS = {
    "sm": 4,
    "md": 8,
    "lg": 12,
    "xl": 16,
    "pill": 999,
}


# ╔══════════════════════════════════════════════════════════════╗
# ║  动效参数                                                    ║
# ╚══════════════════════════════════════════════════════════════╝

ANIMATION = {
    "fast": 150,       # ms — 微交互
    "normal": 250,     # ms — 常规过渡
    "slow": 400,       # ms — 页面级过渡
    "stagger": 50,     # ms — 列表交错延迟
}


# ╔══════════════════════════════════════════════════════════════╗
# ║  窗口配置                                                    ║
# ╚══════════════════════════════════════════════════════════════╝

WINDOW = {
    "title": "Excel 文件批量合并工具",
    "width": 700,
    "height": 580,
    "min_width": 600,
    "min_height": 480,
    "resizable": True,
}


# ╔══════════════════════════════════════════════════════════════╗
# ║  图标映射（Unicode 字符，用于无图标文件时的回退）                   ║
# ╚══════════════════════════════════════════════════════════════╝

ICONS = {
    "folder": "\u2588\u2588",
    "file": "\u25A0",
    "check": "\u2714",
    "cross": "\u2718",
    "warning": "\u26A0",
    "info": "\u2139",
    "arrow_right": "\u279C",
    "merge": "\u2B82",
    "excel": "\u25A3",
}
