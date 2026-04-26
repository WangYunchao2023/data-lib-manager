#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
有关物质提取器 (impurity_extractor.py)
版本: 2.1.0
日期: 2026-04-26

对应检测项：有关物质（HPLC）
已知格式：宽表，第1行批号，每批3列（相对保留时间/峰面积/含量）

元信息行（0-based）：
  行1 → 批号
  行2 → 考察条件（高温/长期）
  行3 → 放置方式（平放）
  行4 → 取样时间（5天/10天/...）
  行5 → 检测日期
  行6 → 是否复测
  行7 → 序列号
  行8 → 子列头（相对保留时间/峰面积/含量）
  行9起 → 检测项数据
"""

from .wide_format import WideFormatExtractor
from .base import read_worksheet


class ImpurityExtractor(WideFormatExtractor):
    """
    有关物质宽表提取器。
    格式特征：
      - 第1行第1列必须是"批号"，或第1行有 >= 3 个子批次号
      - 第9行（0-based=8）有"最大未知单杂"等已知检测项
    """

    name = "impurity"

    META_ROWS = (1, 2, 3, 4, 5, 6)
    SUB_COL_COUNT = 3          # 相对保留时间 / 峰面积 / 含量
    VALUE_ROW_OFFSET = 8       # 从第9行（0-based）开始是检测项
    TEST_ITEMS = {
        '最大未知单杂', '总杂', '杂质M', '杂质J', '杂质K', '杂质N',
        '杂质A', '杂质B', '单个最大杂质', '总杂质',
    }

    def detect(self, ws, rows) -> bool:
        """
        有关物质格式检测：
          - 第1行含"批号"字样
          - 或第1行有 >= 3 个子批次号（格式：LMSxxx-xxxxxx-xx）
          - 第9行含已知有关物质检测项
        """
        if not rows or len(rows) < 9:
            return False

        first_row = rows[0]
        row9 = rows[8]

        # 特征1：第1列第1行是"批号"
        if first_row and str(first_row[0]).strip() == '批号':
            return True

        # 特征2：第1行有 >= 3 个子批次号
        from .base import extract_batches_from_cell
        batch_count = sum(
            1 for c in range(1, len(first_row))
            if extract_batches_from_cell(first_row[c])
        )
        if batch_count >= 3:
            # 特征3：第9行含有关物质关键词
            row9_text = ' '.join(str(c) for c in row9 if c)
            keywords = ['最大未知单杂', '总杂', '杂质', '有关物质', '杂质M', '杂质J']
            if any(kw in row9_text for kw in keywords):
                return True

        return False
