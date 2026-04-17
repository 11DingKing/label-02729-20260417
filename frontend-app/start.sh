#!/bin/bash
# -*- coding: utf-8 -*-
set -e
cd "$(dirname "$0")"

export LANG=zh_CN.UTF-8
export LC_ALL=zh_CN.UTF-8
export TK_SILENCE_DEPRECATION=1

echo ""
echo "============================================"
echo "  Excel 文件批量合并工具 - 一键启动脚本"
echo "============================================"
echo ""

# ────────────────────────────────────────────────
# 1. 检测并安装合适的 Python (Homebrew)
# ────────────────────────────────────────────────

PYTHON_CMD=""

# 检查 Homebrew Python 3.11 或 3.12
if command -v /opt/homebrew/bin/python3 &>/dev/null; then
    BREW_PY="/opt/homebrew/bin/python3"
    TK_VER=$($BREW_PY -c "import tkinter; print(tkinter.Tcl().eval('info patchlevel'))" 2>/dev/null || echo "0.0.0")
    TK_MAJOR=$(echo "$TK_VER" | cut -d. -f1)
    TK_MINOR=$(echo "$TK_VER" | cut -d. -f2)
    if [ "$TK_MAJOR" -ge 8 ] && [ "$TK_MINOR" -ge 6 ]; then
        echo "[✓] 检测到 Homebrew Python (Tk $TK_VER)"
        PYTHON_CMD="$BREW_PY"
    fi
fi

# 如果没有合适的 Python，安装 Homebrew Python
if [ -z "$PYTHON_CMD" ]; then
    echo "[!] 系统 Python 的 Tk 版本过旧，需要安装 Homebrew Python..."
    echo ""
    
    # 检查 Homebrew
    if ! command -v brew &>/dev/null; then
        echo "[错误] 未检测到 Homebrew，请先安装："
        echo '  /bin/bash -c "$(curl -fsSL https://raw.githubusercontent.com/Homebrew/install/HEAD/install.sh)"'
        exit 1
    fi
    
    echo "[1/2] 正在安装 python@3.11 (包含 Tk 8.6+)..."
    brew install python@3.11 python-tk@3.11
    
    # 重新检测
    if [ -f "/opt/homebrew/bin/python3.11" ]; then
        PYTHON_CMD="/opt/homebrew/bin/python3.11"
    elif [ -f "/opt/homebrew/opt/python@3.11/bin/python3.11" ]; then
        PYTHON_CMD="/opt/homebrew/opt/python@3.11/bin/python3.11"
    else
        # 尝试通用路径
        PYTHON_CMD=$(brew --prefix python@3.11)/bin/python3.11
    fi
    
    echo "[✓] Python 3.11 安装完成"
fi

# 验证 Python
if [ -z "$PYTHON_CMD" ] || ! command -v "$PYTHON_CMD" &>/dev/null; then
    echo "[错误] 无法找到合适的 Python，请手动安装："
    echo "  brew install python@3.11 python-tk@3.11"
    exit 1
fi

PY_VER=$($PYTHON_CMD --version 2>&1 | awk '{print $2}')
TK_VER=$($PYTHON_CMD -c "import tkinter; print(tkinter.Tcl().eval('info patchlevel'))" 2>/dev/null || echo "未知")
echo "[✓] 使用 Python $PY_VER (Tk $TK_VER)"

# ────────────────────────────────────────────────
# 2. 创建/更新虚拟环境
# ────────────────────────────────────────────────

VENV_DIR="venv"

if [ ! -d "$VENV_DIR" ]; then
    echo ""
    echo "[2/3] 创建虚拟环境..."
    $PYTHON_CMD -m venv "$VENV_DIR"
    echo "[✓] 虚拟环境已创建"
else
    # 检查虚拟环境的 Python 版本是否匹配
    VENV_PY_VER=$("$VENV_DIR/bin/python3" --version 2>&1 | awk '{print $2}' || echo "0.0.0")
    if [ "$VENV_PY_VER" != "$PY_VER" ]; then
        echo ""
        echo "[!] 虚拟环境 Python 版本不匹配，重新创建..."
        rm -rf "$VENV_DIR"
        $PYTHON_CMD -m venv "$VENV_DIR"
        echo "[✓] 虚拟环境已重新创建"
    fi
fi

# 激活虚拟环境
source "$VENV_DIR/bin/activate"

# ────────────────────────────────────────────────
# 3. 安装/更新依赖
# ────────────────────────────────────────────────

# 检查是否需要安装依赖
NEED_INSTALL=0
if ! python3 -c "import customtkinter" &>/dev/null; then
    NEED_INSTALL=1
fi
if ! python3 -c "import pandas" &>/dev/null; then
    NEED_INSTALL=1
fi

if [ "$NEED_INSTALL" -eq 1 ]; then
    echo ""
    echo "[2/3] 安装项目依赖..."
    pip install --quiet --upgrade pip
    pip install --quiet -r requirements.txt
    echo "[✓] 依赖安装完成"
else
    echo "[✓] 项目依赖已就绪"
fi

# ────────────────────────────────────────────────
# 4. 启动应用
# ────────────────────────────────────────────────

echo ""
echo "[3/3] 启动应用..."
echo ""
echo "============================================"
echo "  正在启动 Excel 文件批量合并工具 ..."
echo "============================================"
echo ""

python3 -m src.main
