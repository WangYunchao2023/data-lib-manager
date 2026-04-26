#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
提取器注册中心 (__init__.py)
版本: 2.1.0
日期: 2026-04-26

功能：
  - 自动发现并注册所有提取器
  - 提供 extract(file_path) 统一入口
  - 依次尝试每个提取器的 detect()，第一个返回 True 的负责 extract()

使用方式：
  from extractors import get_extractor

  extractor = get_extractor(ws, rows)
  result = extractor.extract(ws, rows, file_path)
"""

import importlib
import pkgutil
from pathlib import Path

from .base import BaseExtractor, read_worksheet

__all__ = ['BaseExtractor', 'get_extractor', 'extract_file']

# 显式注册顺序（专用提取器优先，通用兜底放最后）
# 新增提取器时在这里注册
_EXTRACTORS = []


def _load_extractors():
    """延迟加载所有提取器（避免循环导入）。"""
    global _EXTRACTORS
    if _EXTRACTORS:
        return _EXTRACTORS

    # 显式导入专用提取器（顺序很重要！）
    from .impurity_extractor import ImpurityExtractor
    from .assay_extractor import AssayExtractor
    from .moisture_extractor import MoistureExtractor
    from .generic_extractor import GenericExtractor

    _EXTRACTORS = [
        ImpurityExtractor(),    # 有关物质，宽表格式
        AssayExtractor(),       # 含量测定，宽表格式
        MoistureExtractor(),    # 水分测定（占位，后续有样本后完善）
        GenericExtractor(),     # 通用批号锚定（最后兜底）
    ]
    return _EXTRACTORS


def get_extractor(ws, rows: list) -> BaseExtractor:
    """
    遍历所有提取器，返回第一个 detect() 返回 True 的提取器。
    若均不匹配，返回 GenericExtractor 作为最后兜底。
    """
    extractors = _load_extractors()
    for ex in extractors:
        try:
            if ex.detect(ws, rows):
                return ex
        except Exception:
            continue
    # 兜底：使用通用提取器
    return extractors[-1]


def build_structured_results(filepaths: list) -> dict:
    """
    兼容接口：从多个文件构建结构化检测结果。
    与旧版 extract_test_results.build_structured_results 接口一致。
    """
    from collections import defaultdict
    structured = defaultdict(lambda: defaultdict(list))
    for fp in filepaths:
        try:
            file_results = extract_file(fp)
            for batch_id, item_map in file_results.items():
                for item_name, entries in item_map.items():
                    structured[batch_id][item_name].extend(entries)
        except Exception:
            continue
    return dict(structured)


def extract_file(file_path: str) -> dict:
    """
    读取 Excel 文件，尝试所有提取器，返回第一个成功提取的结果。
    返回空字典表示提取失败。
    """
    import openpyxl

    try:
        wb = openpyxl.load_workbook(file_path, data_only=True, read_only=True)
    except Exception:
        return {}

    if not wb.sheetnames:
        return {}

    # 尝试第一个工作表，不行再试其他的
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        try:
            # 先用少量行做 detect
            sample_rows = read_worksheet(ws, max_row=20, max_col=20)
            extractor = get_extractor(ws, sample_rows)

            # 全量提取
            full_rows = read_worksheet(ws)
            result = extractor.extract(ws, full_rows, file_path)
            if result:
                wb.close()
                return result
        except Exception:
            continue

    wb.close()
    return {}
