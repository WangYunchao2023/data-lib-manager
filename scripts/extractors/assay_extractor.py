#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
含量提取器 (assay_extractor.py)
版本: 2.1.0
日期: 2026-04-26

对应检测项：含量测定（HPLC/滴定等）
已知格式：宽表，第1行批号，每批1列（含量%）

与有关物质的主要差异：
  - SUB_COL_COUNT = 1（每批只有1列：含量%）
  - 无"考察条件"行（含量通常不需要加速稳定性条件）
  - 元信息行较少（行2~行5）
  - VALUE_ROW_OFFSET 更靠前
"""

from .wide_format import WideFormatExtractor


class AssayExtractor(WideFormatExtractor):
    """
    含量测定宽表提取器。
    格式特征：
      - 第1行批号横向展开
      - 每批占1列（含量%）
      - 行2~行5为元信息
      - 行6起为检测项
    """

    name = "assay"

    # 含量表通常无考察条件行，元信息行更少
    # 格式（0-based）：
    #   1 → 批号
    #   2 → 取样时间 / 放置方式 / ...
    #   3 → 检测日期
    #   4 → 是否复测
    #   5 → 序列号
    #   6 → 子列头（通常是"含量"或直接是数值）
    #   7起 → 检测项
    META_ROWS = (2, 3, 4, 5)
    SUB_COL_COUNT = 1          # 每批只有1列：含量%
    VALUE_ROW_OFFSET = 7       # 从第8行（0-based）开始是检测项
    TEST_ITEMS = {'含量', '含量测定', '含量均值'}

    def detect(self, ws, rows) -> bool:
        """
        含量格式检测：
          - 第1行有批号
          - 第1行列头含"含量"字样（非有关物质子列头）
          - 子列只有1列（含量%）
        """
        if not rows or len(rows) < 3:
            return False

        from .base import extract_batches_from_cell

        first_row = rows[0]

        # 特征1：第1行有批号
        batch_count = sum(
            1 for c in range(1, len(first_row))
            if extract_batches_from_cell(first_row[c])
        )
        if batch_count < 1:
            return False

        # 特征2：找一个不含批号的列，看其列头是否含"含量"
        # 或扫描所有列头，确认只有1列子列（而非3列）
        # 简化判断：看第2行（子列头行）是否只有含量类关键词
        if len(rows) >= 3:
            row2_text = ' '.join(str(c) for c in rows[2] if c)
            # 含量表特征：列头直接是"含量"或"含量%"或"含量(%)"
            if '含量' in row2_text and '相对保留时间' not in row2_text and '峰面积' not in row2_text:
                return True

        # 特征3：元信息行更少（间接验证）
        # 有关物质有7行元信息，含量通常更少
        if len(rows) >= 6:
            # 检查第2行不是"考察条件"（有关物质有，含量没有）
            row2_label = str(rows[1][0]).strip() if rows[1] and rows[1][0] else ''
            if row2_label != '考察条件' and row2_label != '放置方式':
                # 再确认第8行（有关物质的数据起始行）没有"最大未知单杂"
                if len(rows) >= 9:
                    row9_text = ' '.join(str(c) for c in rows[8] if c)
                    if '最大未知单杂' not in row9_text:
                        return True

        return False
