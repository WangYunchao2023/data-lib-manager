#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
水分提取器 (moisture_extractor.py)
版本: 2.1.0
日期: 2026-04-26

对应检测项：水分测定（KF滴定/干燥失重等）
已知格式：待补充（取决于实际汇总表结构）

TODO: 需要实际水分汇总表样本才能确定：
  - 是否为宽表（批号横向×时间点纵向）
  - 是否为窄表（批号纵向×检测项横向）
  - SUB_COL_COUNT（元信息/结果列数）
  - VALUE_ROW_OFFSET（数据起始行）
"""

from .wide_format import WideFormatExtractor


class MoistureExtractor(WideFormatExtractor):
    """
    水分测定提取器（暂定宽表结构）。

    占位实现：继承 WideFormatExtractor 默认行为。
    后续有实际样本后，需根据真实格式调整：
      - detect() 中补充格式识别特征
      - SUB_COL_COUNT / VALUE_ROW_OFFSET 等类属性
    """

    name = "moisture"

    # 暂定宽表默认配置（水分测定通常较简单，元信息行少）
    META_ROWS = (1, 2, 3, 4)   # 批号/取样时间/检测日期/是否复测
    SUB_COL_COUNT = 1           # 每批1列：水分值
    VALUE_ROW_OFFSET = 5        # 从第6行开始是检测项
    TEST_ITEMS = {'水分', '水分测定', '干燥失重'}

    def detect(self, ws, rows) -> bool:
        """
        水分格式检测（暂定）：
          - 第1行有批号
          - 列头含"水分"字样
          - 元信息行较少（< 6行）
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

        # 特征2：第2行（元信息行）列头含水分关键词
        if len(rows) >= 3:
            row2_text = ' '.join(str(c) for c in rows[2] if c)
            if '水分' in row2_text:
                return True

        return False
