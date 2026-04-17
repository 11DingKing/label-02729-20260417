# -*- coding: utf-8 -*-
"""
Excel Merge Engine — Excel 合并引擎
====================================
核心功能：扫描文件夹内 Excel 文件，读取指定工作表，
执行表头去重合并，输出为新的 Excel 文件。
"""

import os
import logging
from typing import Callable, Optional
from dataclasses import dataclass, field

import pandas as pd
import openpyxl

logger = logging.getLogger(__name__)


# ╔══════════════════════════════════════════════════════════════╗
# ║  数据模型                                                    ║
# ╚══════════════════════════════════════════════════════════════╝

@dataclass
class MergeResult:
    """合并结果"""
    success: bool = False
    output_path: str = ""
    total_files: int = 0
    merged_files: int = 0
    skipped_files: list = field(default_factory=list)
    total_rows: int = 0
    error_message: str = ""
    warnings: list = field(default_factory=list)


@dataclass
class FileInfo:
    """Excel 文件信息"""
    path: str
    filename: str
    size: int
    sheet_exists: bool = False
    row_count: int = 0
    error: str = ""


# ╔══════════════════════════════════════════════════════════════╗
# ║  合并引擎                                                    ║
# ╚══════════════════════════════════════════════════════════════╝

class ExcelMerger:
    """
    Excel 文件批量合并引擎

    职责：
    1. 扫描指定文件夹中的 Excel 文件
    2. 读取每个文件中指定名称的工作表
    3. 执行表头去重（仅保留第一个文件的表头）
    4. 合并所有数据并输出到新文件
    """

    SUPPORTED_EXTENSIONS = (".xlsx", ".xls", ".xlsm")

    def __init__(self):
        self._cancel_flag = False

    def cancel(self):
        """取消当前合并操作"""
        self._cancel_flag = True

    def reset(self):
        """重置取消标记"""
        self._cancel_flag = False

    # ── 扫描文件 ──

    def scan_excel_files(self, folder_path: str) -> list[FileInfo]:
        """
        扫描文件夹中的 Excel 文件

        Args:
            folder_path: 文件夹路径

        Returns:
            Excel 文件信息列表
        """
        files = []

        if not os.path.isdir(folder_path):
            logger.error(f"文件夹不存在: {folder_path}")
            return files

        for filename in sorted(os.listdir(folder_path)):
            filepath = os.path.join(folder_path, filename)

            if not os.path.isfile(filepath):
                continue

            _, ext = os.path.splitext(filename)
            if ext.lower() not in self.SUPPORTED_EXTENSIONS:
                continue

            file_info = FileInfo(
                path=filepath,
                filename=filename,
                size=os.path.getsize(filepath),
            )
            files.append(file_info)

        logger.info(f"扫描到 {len(files)} 个 Excel 文件")
        return files

    # ── 验证工作表 ──

    def validate_sheet_in_files(
        self,
        files: list[FileInfo],
        sheet_name: str,
    ) -> list[FileInfo]:
        """
        验证每个文件中是否包含指定工作表

        Args:
            files: 文件信息列表
            sheet_name: 工作表名称

        Returns:
            更新后的文件信息列表（含 sheet_exists 标记）
        """
        for file_info in files:
            try:
                if file_info.path.lower().endswith(".xls"):
                    # 对 .xls 文件使用 xlrd 引擎
                    try:
                        xl = pd.ExcelFile(file_info.path, engine="xlrd")
                    except ImportError:
                        xl = pd.ExcelFile(file_info.path)
                else:
                    xl = pd.ExcelFile(file_info.path, engine="openpyxl")

                if sheet_name in xl.sheet_names:
                    file_info.sheet_exists = True
                    df = xl.parse(sheet_name)
                    file_info.row_count = len(df)
                else:
                    file_info.sheet_exists = False
                    file_info.error = (
                        f"工作表 '{sheet_name}' 不存在，"
                        f"可用工作表: {', '.join(xl.sheet_names)}"
                    )

                xl.close()

            except Exception as e:
                file_info.sheet_exists = False
                file_info.error = f"读取失败: {str(e)}"
                logger.warning(f"读取文件失败 {file_info.filename}: {e}")

        return files

    # ── 执行合并 ──

    def merge(
        self,
        folder_path: str,
        sheet_name: str,
        output_path: str,
        progress_callback: Optional[Callable[[int, int, str], None]] = None,
        log_callback: Optional[Callable[[str, str], None]] = None,
    ) -> MergeResult:
        """
        执行 Excel 文件批量合并

        Args:
            folder_path: 源文件夹路径
            sheet_name: 要合并的工作表名称
            output_path: 输出文件路径
            progress_callback: 进度回调 (current, total, message)
            log_callback: 日志回调 (level, message)

        Returns:
            MergeResult 合并结果
        """
        self._cancel_flag = False
        result = MergeResult()

        def _log(level: str, msg: str):
            if log_callback:
                log_callback(level, msg)
            log_func = getattr(logger, level, logger.info)
            log_func(msg)

        def _progress(current: int, total: int, msg: str):
            if progress_callback:
                progress_callback(current, total, msg)

        try:
            # ── 阶段 1: 扫描文件 ──
            _log("info", f"正在扫描文件夹: {folder_path}")
            _progress(0, 100, "扫描文件夹...")

            files = self.scan_excel_files(folder_path)
            result.total_files = len(files)

            if not files:
                result.error_message = "文件夹中没有找到 Excel 文件"
                _log("error", result.error_message)
                return result

            _log("info", f"找到 {len(files)} 个 Excel 文件")

            # ── 阶段 2: 验证工作表 ──
            _log("info", f"正在验证工作表 '{sheet_name}' ...")
            _progress(5, 100, "验证工作表...")

            files = self.validate_sheet_in_files(files, sheet_name)

            valid_files = [f for f in files if f.sheet_exists]
            invalid_files = [f for f in files if not f.sheet_exists]

            if not valid_files:
                result.error_message = (
                    f"所有文件中均未找到工作表 '{sheet_name}'。\n"
                    f"请检查工作表名称是否正确。"
                )
                for f in invalid_files:
                    result.skipped_files.append(f"{f.filename}: {f.error}")
                _log("error", result.error_message)
                return result

            if invalid_files:
                for f in invalid_files:
                    result.skipped_files.append(f"{f.filename}: {f.error}")
                    result.warnings.append(
                        f"跳过文件 {f.filename}: {f.error}"
                    )
                    _log("warning", f"跳过: {f.filename} — {f.error}")

            _log("info", f"有效文件: {len(valid_files)} / {len(files)}")

            # ── 阶段 3: 读取并合并数据 ──
            _log("info", "开始读取数据并合并...")

            all_dataframes = []
            header_columns = None

            for idx, file_info in enumerate(valid_files):
                if self._cancel_flag:
                    result.error_message = "用户取消了合并操作"
                    _log("warning", result.error_message)
                    return result

                progress_pct = 10 + int((idx / len(valid_files)) * 75)
                _progress(
                    progress_pct,
                    100,
                    f"处理 ({idx + 1}/{len(valid_files)}): {file_info.filename}",
                )
                _log("info", f"读取: {file_info.filename} ({file_info.row_count} 行)")

                try:
                    engine = "xlrd" if file_info.path.lower().endswith(".xls") else "openpyxl"
                    try:
                        df = pd.read_excel(
                            file_info.path,
                            sheet_name=sheet_name,
                            engine=engine,
                        )
                    except ImportError:
                        df = pd.read_excel(
                            file_info.path,
                            sheet_name=sheet_name,
                        )

                    if df.empty:
                        _log("warning", f"文件 {file_info.filename} 的工作表为空，已跳过")
                        result.warnings.append(f"{file_info.filename}: 工作表数据为空")
                        continue

                    # 表头去重：使用第一个文件的列作为基准
                    if header_columns is None:
                        header_columns = list(df.columns)
                        _log("info", f"表头列数: {len(header_columns)} 列")
                        all_dataframes.append(df)
                    else:
                        # 对齐列：保持与第一个文件相同的列顺序
                        # 如果当前文件有多余列，记录警告；缺少列则用 NaN 填充
                        current_cols = set(df.columns)
                        base_cols = set(header_columns)

                        extra_cols = current_cols - base_cols
                        missing_cols = base_cols - current_cols

                        if extra_cols:
                            _log(
                                "warning",
                                f"{file_info.filename}: 存在额外列 "
                                f"{list(extra_cols)}，已忽略",
                            )
                            result.warnings.append(
                                f"{file_info.filename}: 忽略额外列 {list(extra_cols)}"
                            )

                        if missing_cols:
                            _log(
                                "warning",
                                f"{file_info.filename}: 缺少列 "
                                f"{list(missing_cols)}，将用空值填充",
                            )
                            result.warnings.append(
                                f"{file_info.filename}: 缺少列 {list(missing_cols)}"
                            )

                        # 仅保留基准列，并按原顺序排列
                        df_aligned = df.reindex(columns=header_columns)
                        all_dataframes.append(df_aligned)

                    result.merged_files += 1

                except Exception as e:
                    error_msg = f"处理文件 {file_info.filename} 时出错: {str(e)}"
                    _log("error", error_msg)
                    result.skipped_files.append(error_msg)
                    result.warnings.append(error_msg)

            if not all_dataframes:
                result.error_message = "没有有效数据可以合并"
                _log("error", result.error_message)
                return result

            # ── 阶段 4: 合并 DataFrame ──
            _progress(88, 100, "合并数据...")
            _log("info", "正在合并所有数据...")

            merged_df = pd.concat(all_dataframes, ignore_index=True)
            result.total_rows = len(merged_df)

            _log("info", f"合并完成: 共 {result.total_rows} 行数据")

            # ── 阶段 5: 写入输出文件 ──
            _progress(92, 100, "写入输出文件...")
            _log("info", f"正在写入: {output_path}")

            # 确保输出目录存在
            output_dir = os.path.dirname(output_path)
            if output_dir and not os.path.exists(output_dir):
                os.makedirs(output_dir, exist_ok=True)

            # 写入 Excel 文件
            with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
                merged_df.to_excel(
                    writer,
                    sheet_name=sheet_name,
                    index=False,
                )

                # 自动调整列宽
                worksheet = writer.sheets[sheet_name]
                for col_idx, column in enumerate(merged_df.columns, 1):
                    max_length = max(
                        len(str(column)),
                        merged_df[column].astype(str).str.len().max()
                        if not merged_df[column].empty
                        else 0,
                    )
                    adjusted_width = min(max_length + 4, 50)
                    col_letter = openpyxl.utils.get_column_letter(col_idx)
                    worksheet.column_dimensions[col_letter].width = adjusted_width

            _progress(100, 100, "合并完成！")
            _log("success", f"合并成功！共合并 {result.merged_files} 个文件，{result.total_rows} 行数据")
            _log("info", f"输出文件: {output_path}")

            result.success = True
            result.output_path = output_path

        except PermissionError:
            result.error_message = (
                f"无法写入文件: {output_path}\n"
                "请检查文件是否被其他程序占用，或选择其他保存位置。"
            )
            _log("error", result.error_message)

        except Exception as e:
            result.error_message = f"合并过程中发生未知错误: {str(e)}"
            _log("error", result.error_message)
            logger.exception("合并异常")

        return result
