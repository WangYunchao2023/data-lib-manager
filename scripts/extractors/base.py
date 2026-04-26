#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
提取器基类 & 公共组件 (base.py)
版本: 2.1.0
日期: 2026-04-26

包含：
  - BaseExtractor 抽象基类
  - 所有提取器共用的常量、工具函数
  - 元信息标签集
  - 数值清洗规则
"""

import re
from abc import ABC, abstractmethod
from collections import defaultdict
from typing import Optional

# ─────────────────────────────────────────────
# 全局配置
# ─────────────────────────────────────────────
NUMERIC_TEST_ITEMS = {
    '最大未知单杂', '总杂', '杂质M', '杂质J', '杂质K', '杂质N',
    '单个最大杂质', '总杂质', '杂质A', '杂质B', '杂质C', '杂质D',
    '有关物质', '含量', '水分', '渗透压', '装量',
    '澄明度', '可见异物', '不溶性微粒', '粘度', '渗透压摩尔浓度',
}

METADATA_LABELS = {
    '考察条件', '放置方式', '取样时间', '检测日期', '是否复测', '序列号',
    '色谱柱', '流动相', '流速', '柱温', '检测波长', '温度', '湿度',
}

IGNORED_VALUES = {'忽略不计', 'N/A', '—', '-', '', 'None', '无', '正常'}

# 批号模式
SUB_BATCH_PATTERN = re.compile(r'LMS\d{3}-\d{6}(?:-\d{2})?', re.IGNORECASE)
BATCH_PATTERN = re.compile(
    r'(?<!\d)([A-Z]{2,}\d{3,}|[A-Z]+\d{2,}|[a-zA-Z]{2,}\d{3,}|LOT[_\-]?\w+|批号[_\-]?\w+)(?![0-9]{2,})',
    re.IGNORECASE
)


# ─────────────────────────────────────────────
# 工具函数
# ─────────────────────────────────────────────
def col_to_letter(col_idx_1based: int) -> str:
    result = ""
    while col_idx_1based > 0:
        col_idx_1based, remainder = divmod(col_idx_1based - 1, 26)
        result = chr(65 + remainder) + result
    return result


def cell_ref(row_1based: int, col_1based: int) -> str:
    return f"{col_to_letter(col_1based)}{row_1based}"


def clean_numeric(val) -> Optional[float]:
    if val is None:
        return None
    if isinstance(val, (int, float)):
        return round(float(val), 4)
    s = str(val).strip()
    if s in IGNORED_VALUES:
        return 0.0
    try:
        return round(float(s), 4)
    except ValueError:
        return None


def extract_batches_from_cell(cell_val) -> list:
    """两-pass批号提取：优先精确子批次号，其次通用模式"""
    if not cell_val:
        return []
    text = str(cell_val).strip()
    exact = SUB_BATCH_PATTERN.findall(text)
    if exact:
        return exact
    generic = BATCH_PATTERN.findall(text)
    return [m for m in generic if len(m) >= 4]


def label_canonical(label: str) -> str:
    if not label:
        return ''
    s = str(label).strip()
    s = re.sub(r'\s*\(.*?\)', '', s)
    s = re.sub(r'\s*\[.*?\]', '', s)
    s = re.sub(r'报告值$', '', s)
    return s.strip()


def infer_unit(test_item: str) -> str:
    s = test_item.lower()
    if s in ('有关物质', '总杂', '最大未知单杂', '杂质m', '杂质a', '杂质b'):
        return '%'
    if '含量' in s:
        return '%'
    if 'pH' in s or 'ph' in s:
        return ''
    if '水分' in s:
        return '%'
    if '渗透压' in s:
        return 'mOsmol/kg'
    if '装量' in s:
        return 'ml'
    return ''


def read_worksheet(ws, max_row: int = 500, max_col: int = 200):
    """
    读取工作表内容为二维列表。
    使用 iter_rows 批量读取，避免逐格 openpyxl 访问 O(n) 瓶颈。
    """
    rows = []
    for row in ws.iter_rows(
        min_row=1, max_row=min(ws.max_row, max_row),
        min_col=1, max_col=min(ws.max_column, max_col),
        values_only=True
    ):
        rows.append(list(row))
    return rows


# ─────────────────────────────────────────────
# 格式检测辅助
# ─────────────────────────────────────────────
def detect_layout_pattern(ws) -> str:
    """
    检测工作表排版模式：
    - 'wide':       批号在第1行横向展开（宽表）
    - 'narrow':     批号在第1列纵向展开（窄表）
    - 'batch_anchored': 批号散布，需锚定扫描
    - 'unknown':    无法判断
    """
    rows = read_worksheet(ws, max_row=50, max_col=100)
    if not rows or len(rows) < 2:
        return 'unknown'

    first_row = rows[0]

    # 宽表特征：第1行含 >= 2 个批号
    batch_in_first_row = sum(
        1 for c in range(1, min(len(first_row), len(rows[0])))
        if extract_batches_from_cell(first_row[c])
    )
    if batch_in_first_row >= 2:
        return 'wide'

    # 窄表特征：第1列含 >= 3 个批号
    batch_in_first_col = sum(
        1 for r in range(1, min(len(rows), 30))
        if rows[r-1] and extract_batches_from_cell(rows[r-1][0])
    )
    if batch_in_first_col >= 3:
        return 'narrow'

    return 'unknown'


# ─────────────────────────────────────────────
# 基类
# ─────────────────────────────────────────────
class BaseExtractor(ABC):
    """
    提取器抽象基类。

    子类需要实现：
      - name: str          — 提取器名称
      - detect(ws, rows)   — 判断工作表是否属于本提取器处理类型
      - extract(ws, rows, file_path) — 执行提取逻辑

    detect() 应做轻量级特征检测（读前20行前10列即可），
    避免全量读取。extract() 使用 read_worksheet() 全量读取的数据。
    """

    name: str = "base"

    def __repr__(self):
        return f"<{self.__class__.__name__}>"

    @abstractmethod
    def detect(self, ws, rows: list) -> bool:
        """
        检测工作表是否属于本提取器类型。
        - ws: openpyxl Worksheet 对象（仅用于读取前若干行）
        - rows: read_worksheet(ws, max_row=20, max_col=10) 的采样结果
        返回 True 表示本提取器负责处理。
        """
        raise NotImplementedError

    @abstractmethod
    def extract(self, ws, rows: list, file_path: str) -> dict:
        """
        执行提取。
        - ws: openpyxl Worksheet 对象
        - rows: read_worksheet(ws) 全量数据（由调用方传入避免重复读取）
        - file_path: 来源文件路径（用于 source_file 字段）

        返回结构：
          {
            "batch_id": {
              "检测项名": [
                {"report_value": 0.05, "conditions": "高温", ...},
                ...
              ]
            }
          }
        """
        raise NotImplementedError
