# -*- coding: utf-8 -*-
"""
Input Validator — 输入验证器
=============================
对用户输入的文件夹路径、工作表名称、输出路径等进行合法性校验。
"""

import os
import re
import logging
from dataclasses import dataclass

logger = logging.getLogger(__name__)


@dataclass
class ValidationResult:
    """验证结果"""
    valid: bool
    message: str = ""


class InputValidator:
    """输入验证器"""

    # Excel 工作表名称的非法字符
    INVALID_SHEET_CHARS = re.compile(r'[\\/*?\[\]:]')

    # Excel 工作表名称最大长度
    MAX_SHEET_NAME_LENGTH = 31

    @staticmethod
    def validate_folder_path(path: str) -> ValidationResult:
        """
        验证文件夹路径

        检查项：
        1. 路径非空
        2. 路径存在
        3. 是目录（非文件）
        4. 有读取权限

        Args:
            path: 文件夹路径

        Returns:
            ValidationResult
        """
        if not path or not path.strip():
            return ValidationResult(
                valid=False,
                message="请输入或选择文件夹路径",
            )

        path = path.strip()

        if not os.path.exists(path):
            return ValidationResult(
                valid=False,
                message=f"路径不存在: {path}",
            )

        if not os.path.isdir(path):
            return ValidationResult(
                valid=False,
                message=f"指定路径不是文件夹: {path}",
            )

        if not os.access(path, os.R_OK):
            return ValidationResult(
                valid=False,
                message=f"没有读取权限: {path}",
            )

        return ValidationResult(valid=True, message="文件夹路径有效")

    @classmethod
    def validate_sheet_name(cls, name: str) -> ValidationResult:
        """
        验证工作表名称

        检查项：
        1. 名称非空
        2. 长度不超过 31 个字符
        3. 不包含非法字符 \\ / * ? [ ] :
        4. 名称不为 'History'（Excel 保留名）
        5. 不以单引号开头或结尾

        Args:
            name: 工作表名称

        Returns:
            ValidationResult
        """
        if not name or not name.strip():
            return ValidationResult(
                valid=False,
                message="请输入工作表名称",
            )

        name = name.strip()

        if len(name) > cls.MAX_SHEET_NAME_LENGTH:
            return ValidationResult(
                valid=False,
                message=f"工作表名称不能超过 {cls.MAX_SHEET_NAME_LENGTH} 个字符",
            )

        if cls.INVALID_SHEET_CHARS.search(name):
            return ValidationResult(
                valid=False,
                message="工作表名称不能包含以下字符: \\ / * ? [ ] :",
            )

        if name.lower() == "history":
            return ValidationResult(
                valid=False,
                message="'History' 是 Excel 保留名称，不能用作工作表名",
            )

        if name.startswith("'") or name.endswith("'"):
            return ValidationResult(
                valid=False,
                message="工作表名称不能以单引号开头或结尾",
            )

        return ValidationResult(valid=True, message="工作表名称有效")

    @staticmethod
    def validate_output_path(path: str) -> ValidationResult:
        """
        验证输出文件路径

        检查项：
        1. 路径非空
        2. 文件扩展名为 .xlsx
        3. 父目录存在或可创建
        4. 有写入权限

        Args:
            path: 输出文件路径

        Returns:
            ValidationResult
        """
        if not path or not path.strip():
            return ValidationResult(
                valid=False,
                message="请指定输出文件的保存路径",
            )

        path = path.strip()

        # 检查扩展名
        _, ext = os.path.splitext(path)
        if ext.lower() != ".xlsx":
            return ValidationResult(
                valid=False,
                message="输出文件必须为 .xlsx 格式",
            )

        # 检查父目录
        parent_dir = os.path.dirname(path)
        if parent_dir and not os.path.exists(parent_dir):
            try:
                os.makedirs(parent_dir, exist_ok=True)
            except PermissionError:
                return ValidationResult(
                    valid=False,
                    message=f"无法创建输出目录: {parent_dir}",
                )
            except OSError as e:
                return ValidationResult(
                    valid=False,
                    message=f"创建输出目录失败: {str(e)}",
                )

        # 检查写入权限
        check_dir = parent_dir if parent_dir else "."
        if os.path.exists(check_dir) and not os.access(check_dir, os.W_OK):
            return ValidationResult(
                valid=False,
                message=f"没有写入权限: {check_dir}",
            )

        # 检查文件是否已存在且被占用
        if os.path.exists(path):
            try:
                with open(path, "a"):
                    pass
            except PermissionError:
                return ValidationResult(
                    valid=False,
                    message="输出文件被其他程序占用，请关闭后重试",
                )

        return ValidationResult(valid=True, message="输出路径有效")
