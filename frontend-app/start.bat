@echo off
chcp 65001 >nul
setlocal enabledelayedexpansion
cd /d "%~dp0"

set APP_NAME=Excel 文件批量合并工具
set PYTHON_CMD=

echo ============================================
echo   %APP_NAME% - 一键启动脚本
echo ============================================
echo.

:: ── [1/3] 检测 Python 环境 ──

echo [1/3] 检测 Python 环境...

:: 尝试 python3
where python3 >nul 2>&1
if %errorlevel% equ 0 (
    set PYTHON_CMD=python3
    goto :python_found
)

:: 尝试 python
where python >nul 2>&1
if %errorlevel% equ 0 (
    set PYTHON_CMD=python
    goto :python_found
)

:: 尝试 py
where py >nul 2>&1
if %errorlevel% equ 0 (
    set PYTHON_CMD=py -3
    goto :python_found
)

echo   ✗ Python 未安装
echo.
echo   正在打开 Python 下载页面...
start https://www.python.org/downloads/
echo.
echo   请安装 Python 3.9+ 后重新运行此脚本
echo   安装时请勾选 "Add Python to PATH"
pause
exit /b 1

:python_found
for /f "tokens=*" %%v in ('%PYTHON_CMD% --version 2^>^&1') do set PY_VERSION=%%v
echo   ✓ %PY_VERSION%

:: 检查 tkinter
%PYTHON_CMD% -c "import tkinter" 2>nul
if %errorlevel% neq 0 (
    echo   ✗ tkinter 未安装
    echo   请重新安装 Python 并确保勾选 "tcl/tk and IDLE"
    pause
    exit /b 1
)
echo   ✓ tkinter 已安装

:: ── [2/3] 创建虚拟环境并安装依赖 ──

echo.
echo [2/3] 检查项目依赖...

if not exist "venv" (
    echo   正在创建虚拟环境...
    %PYTHON_CMD% -m venv venv
    echo   ✓ 虚拟环境已创建
)

:: 激活虚拟环境
call venv\Scripts\activate.bat

:: 检查依赖
python -c "import customtkinter, pandas, openpyxl" 2>nul
if %errorlevel% neq 0 (
    echo   正在安装项目依赖（首次运行需要几分钟）...
    pip install --upgrade pip -q
    pip install -r requirements.txt -q
    if %errorlevel% neq 0 (
        echo   ❌ 依赖安装失败
        pause
        exit /b 1
    )
    echo   ✓ 依赖安装完成
) else (
    echo   ✓ 项目依赖已就绪
)

:: ── [3/3] 启动应用 ──

echo.
echo [3/3] 启动应用...
echo.
echo ============================================
echo   正在启动 %APP_NAME% ...
echo ============================================
echo.

python -m src.main

if %errorlevel% neq 0 (
    echo.
    echo   应用启动失败，请检查错误信息
    pause
)
