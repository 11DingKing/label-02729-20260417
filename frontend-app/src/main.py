# -*- coding: utf-8 -*-
"""
Excel Batch Merger — 主入口
==============================
Excel 文件批量合并工具的启动入口。
自动检测 Tk 版本，选择合适的 GUI 实现。
"""

import sys
import os
import logging
import tkinter as tk
from datetime import datetime

# 确保项目根目录在 sys.path 中
_project_root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if _project_root not in sys.path:
    sys.path.insert(0, _project_root)


def setup_logging():
    """配置日志系统"""
    log_dir = os.path.join(_project_root, "logs")
    os.makedirs(log_dir, exist_ok=True)

    log_file = os.path.join(
        log_dir,
        f"excel_merger_{datetime.now().strftime('%Y%m%d')}.log",
    )

    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s [%(levelname)s] %(name)s: %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
        handlers=[
            logging.FileHandler(log_file, encoding="utf-8"),
            logging.StreamHandler(sys.stdout),
        ],
    )

    # 降低第三方库的日志级别
    logging.getLogger("PIL").setLevel(logging.WARNING)
    logging.getLogger("openpyxl").setLevel(logging.WARNING)


def get_tk_version() -> tuple:
    """获取 Tk 版本号"""
    try:
        version_str = tk.Tcl().eval("info patchlevel")
        parts = version_str.split(".")
        return tuple(int(p) for p in parts[:2])
    except Exception:
        return (8, 5)


def check_dependencies():
    """检查必要依赖是否已安装"""
    missing = []

    try:
        import pandas  # noqa: F401
    except ImportError:
        missing.append("pandas")

    try:
        import openpyxl  # noqa: F401
    except ImportError:
        missing.append("openpyxl")

    if missing:
        print("=" * 50)
        print("  缺少必要依赖，请先安装：")
        print(f"  pip install {' '.join(missing)}")
        print("=" * 50)
        print()
        print("  或运行以下命令安装所有依赖：")
        requirements_path = os.path.join(_project_root, "requirements.txt")
        print(f"  pip install -r {requirements_path}")
        print("=" * 50)
        sys.exit(1)


def main():
    """应用主入口"""
    # 1. 检查依赖
    check_dependencies()

    # 2. 配置日志
    setup_logging()
    logger = logging.getLogger(__name__)
    logger.info("Excel 文件批量合并工具启动")

    # 3. 检测 Tk 版本，选择 GUI 实现
    tk_version = get_tk_version()
    logger.info(f"Tcl/Tk 版本: {tk_version[0]}.{tk_version[1]}")

    try:
        if tk_version >= (8, 6):
            # Tk 8.6+ 尝试使用 customtkinter
            try:
                import customtkinter  # noqa: F401
                from src.gui.app import ExcelMergerApp

                logger.info("使用 customtkinter 界面")
                app = ExcelMergerApp()
                logger.info("应用窗口已创建")
                app.mainloop()
            except ImportError:
                logger.warning("customtkinter 未安装，使用原生界面")
                _run_native_gui(logger)
            except Exception as e:
                logger.warning(f"customtkinter 加载失败: {e}，回退到原生界面")
                _run_native_gui(logger)
        else:
            # Tk 8.5 使用原生 tkinter
            logger.info("Tk 版本较旧 (<8.6)，使用原生 tkinter 界面")
            _run_native_gui(logger)

    except Exception as e:
        logger.exception(f"应用启动失败: {e}")
        print(f"\n应用启动失败: {e}")
        print("请检查日志文件获取详细信息。")
        sys.exit(1)

    logger.info("应用已退出")


def _run_native_gui(logger):
    """运行原生 tkinter GUI"""
    from src.gui.app_native import ExcelMergerAppNative

    root = tk.Tk()
    app = ExcelMergerAppNative(root)
    logger.info("应用窗口已创建 (原生 tkinter)")
    app.run()


if __name__ == "__main__":
    main()
