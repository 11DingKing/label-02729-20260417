# -*- coding: utf-8 -*-
"""
File Utilities — 文件工具函数
==============================
提供文件扫描、大小格式化等辅助功能。
"""

import os
import logging
from datetime import datetime

logger = logging.getLogger(__name__)


def get_file_size_str(size_bytes: int) -> str:
    """
    将文件大小（字节）转换为人类可读的字符串

    Args:
        size_bytes: 文件大小（字节）

    Returns:
        格式化后的字符串，如 "1.5 MB"
    """
    if size_bytes < 0:
        return "0 B"

    units = [
        ("GB", 1024 ** 3),
        ("MB", 1024 ** 2),
        ("KB", 1024),
        ("B", 1),
    ]

    for unit_name, unit_size in units:
        if size_bytes >= unit_size:
            value = size_bytes / unit_size
            if value == int(value):
                return f"{int(value)} {unit_name}"
            return f"{value:.1f} {unit_name}"

    return "0 B"


def count_excel_files(folder_path: str) -> int:
    """
    统计文件夹中 Excel 文件的数量

    Args:
        folder_path: 文件夹路径

    Returns:
        Excel 文件数量
    """
    if not os.path.isdir(folder_path):
        return 0

    excel_extensions = (".xlsx", ".xls", ".xlsm")
    count = 0

    for filename in os.listdir(folder_path):
        filepath = os.path.join(folder_path, filename)
        if os.path.isfile(filepath):
            _, ext = os.path.splitext(filename)
            if ext.lower() in excel_extensions:
                count += 1

    return count


def ensure_directory(path: str) -> bool:
    """
    确保目录存在，不存在则创建

    Args:
        path: 目录路径

    Returns:
        True 表示目录已存在或创建成功
    """
    try:
        if not os.path.exists(path):
            os.makedirs(path, exist_ok=True)
        return True
    except OSError as e:
        logger.error(f"创建目录失败 {path}: {e}")
        return False


def generate_output_filename(folder_path: str, sheet_name: str) -> str:
    """
    根据文件夹名和工作表名自动生成输出文件名

    Args:
        folder_path: 源文件夹路径
        sheet_name: 工作表名称

    Returns:
        建议的输出文件名
    """
    folder_name = os.path.basename(os.path.normpath(folder_path))
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    filename = f"{folder_name}_{sheet_name}_合并结果_{timestamp}.xlsx"

    # 清理文件名中的非法字符
    illegal_chars = '<>:"/\\|?*'
    for char in illegal_chars:
        filename = filename.replace(char, "_")

    return filename


def get_default_output_path(folder_path: str, sheet_name: str) -> str:
    """
    获取默认的输出文件路径

    默认保存到源文件夹的上级目录

    Args:
        folder_path: 源文件夹路径
        sheet_name: 工作表名称

    Returns:
        默认输出文件完整路径
    """
    parent_dir = os.path.dirname(os.path.normpath(folder_path))
    filename = generate_output_filename(folder_path, sheet_name)
    return os.path.join(parent_dir, filename)


def format_timestamp() -> str:
    """获取当前时间的格式化字符串"""
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")
