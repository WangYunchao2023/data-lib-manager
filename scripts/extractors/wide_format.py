#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
宽表格式基类 (wide_format.py)
版本: 2.1.0
日期: 2026-04-26

宽表格式定义：
  第1行：批号（横向，每批占 N 列，N 由子列结构决定）
  第2行：元信息（考察条件、放置方式...，与批号同列对应）
  第3行：元信息（取样时间...）
  第4行：元信息（检测日期...）
  第5行：元信息（是否复测...）
  第6行：元信息（序列号...）
  第7行：子列头（相对保留时间、峰面积、含量）× N
  第8行起：检测项数据行

子类只需覆盖：
  - META_ROWS: tuple — 元信息行在 rows 中的索引（0-based）
  - SUB_COL_COUNT: int — 每个批号的子列数（如3=相对保留时间/峰面积/含量）
  - VALUE_ROW_OFFSET: int — 从第几行（0-based）开始是检测项
  - TEST_ITEMS: set — 认识的检测项名称集合
  - detect() — 识别是否属于自己的格式
"""

import re
from collections import defaultdict
from typing import Optional

from .base import (
    BaseExtractor, read_worksheet,
    cell_ref, clean_numeric, label_canonical,
    extract_batches_from_cell, infer_unit,
    NUMERIC_TEST_ITEMS, METADATA_LABELS, IGNORED_VALUES,
)


class WideFormatExtractor(BaseExtractor):
    """
    宽表格式提取器基类。

    子类通过类属性配置元信息行、子列数、检测项集合，
    无需重写 extract() 主体逻辑。
    """

    # ── 子类覆盖这些属性 ──

    # 元信息行在 rows 中的索引（0-based）。格式：[行索引, ...]
    META_ROWS: tuple = (1, 2, 3, 4, 5, 6)

    # 每个批号的子列数（含量=1，相对保留时间/峰面积/含量=3）
    SUB_COL_COUNT: int = 3

    # 从第几行（0-based）开始是检测项数据
    VALUE_ROW_OFFSET: int = 7

    # 认识的检测项名称集合（用于判断是否数值型）
    TEST_ITEMS: set = NUMERIC_TEST_ITEMS

    # ── 通用逻辑 ──

    def extract(self, ws, rows: list, file_path: str) -> dict:
        """
        宽表提取通用逻辑。
        子类覆盖 _get_meta() 可定制元信息获取方式。
        """
        results = defaultdict(lambda: defaultdict(list))
        nrows = len(rows)
        if nrows <= self.VALUE_ROW_OFFSET:
            return {}

        first_row = rows[0]

        # 第一步：收集所有批号-列位置映射
        # batch_col_map: {batch_id: [col0, col1, ...]}  0-based
        batch_col_map = self._collect_batch_cols(first_row)
        if not batch_col_map:
            return {}

        # 第二步：遍历检测项数据行
        for row_idx in range(self.VALUE_ROW_OFFSET, nrows):
            row = rows[row_idx]
            label = str(row[0]).strip() if row[0] else ''
            if not label or label in (*METADATA_LABELS, '报告值', 'None', ''):
                continue

            is_numeric = self._is_numeric_item(label)
            is_report_row = self._is_report_row(rows, row_idx)

            # 遍历每个批号的每一列
            for batch_id, batch_cols in batch_col_map.items():
                for batch_col in batch_cols:
                    sub = batch_id.split('-', 1)[-1] if '-' in batch_id else batch_id

                    if is_numeric:
                        # 含量列位置：batch_col + (SUB_COL_COUNT - 1)
                        val_col = batch_col + (self.SUB_COL_COUNT - 1)
                        raw_val = row[val_col] if val_col < len(row) else None
                        raw_num = clean_numeric(raw_val)

                        if raw_num is not None:
                            meta = self._get_meta(rows, batch_col)
                            entry = {
                                "report_value": raw_num,
                                "raw_value": raw_num,
                                "unit": "%",
                                "source_cell": cell_ref(row_idx + 1, val_col + 1),
                                "source_file": file_path,
                                "sub_batch": sub,
                            }
                            entry.update(meta)

                            # 如果下一行是报告值行，尝试读取报告值
                            if is_report_row and row_idx + 1 < nrows:
                                report_row = rows[row_idx + 1]
                                report_val = clean_numeric(
                                    report_row[val_col] if val_col < len(report_row) else None
                                )
                                if report_val is not None:
                                    entry["report_value"] = report_val

                            results[batch_id][label].append(entry)
                    else:
                        # 非数值型（如其他单个杂质名）
                        val_col = batch_col + (self.SUB_COL_COUNT - 1)
                        val = row[val_col] if val_col < len(row) else None
                        if val is not None:
                            val_str = str(val).strip()
                            if val_str and val_str not in IGNORED_VALUES:
                                results[batch_id][label].append({
                                    "value": val_str,
                                    "source_cell": cell_ref(row_idx + 1, val_col + 1),
                                    "source_file": file_path,
                                    "sub_batch": sub,
                                })

        return dict(results)

    def _collect_batch_cols(self, first_row) -> dict:
        """收集第1行中所有批号及其列位置。子类可覆盖以定制识别逻辑。"""
        batch_col_map = defaultdict(list)
        for col in range(1, len(first_row)):
            cell_val = first_row[col]
            if cell_val:
                batches = extract_batches_from_cell(cell_val)
                for b in batches:
                    batch_col_map[b].append(col)
        return batch_col_map

    def _is_numeric_item(self, label: str) -> bool:
        """判断是否为数值型检测项。子类可扩展。"""
        if label in self.TEST_ITEMS:
            return True
        if re.match(r'其他单个杂质\d+', label) is not None:
            return True
        return False

    def _is_report_row(self, rows: list, row_idx: int) -> bool:
        """判断下一行是否为报告值行。"""
        if row_idx + 1 >= len(rows):
            return False
        next_label = str(rows[row_idx + 1][0]).strip() if rows[row_idx + 1][0] else ''
        return next_label == '报告值'

    def _get_meta(self, rows: list, batch_col: int) -> dict:
        """
        获取指定批号列的元信息。

        读取顺序：
          策略1 — 直接用 batch_col 读（适用于元信息与批次同列的情况）
          策略2 — 跨区块匹配：当策略1读到的条件为空，且批次位于左侧批次区时，
                   在第二批次区块中找到同一批次，再用那里的元信息

        本表特殊结构：
          第一批次区块（cols 1-52）：只有检测日期、序列号，无条件/取样时间
          第二批次区块（cols 55+）：有完整元信息（条件/取样时间/日期/序列号）
          两区块包含相同的批次ID（用于区分初始检测 vs 稳定性考察）
        """
        meta = {}
        meta_row_keys = [
            (1, 'conditions', '考察条件'),
            (2, 'placement', '放置方式'),
            (3, 'sampling_time', '取样时间'),
            (4, 'test_date', '检测日期'),
            (5, 'is_rerun', '是否复测'),
            (6, 'sequence_no', '序列号'),
        ]

        # ── 策略1：直接用 batch_col 读 ──────────────────────
        for row_idx_0based, key, label in meta_row_keys:
            if row_idx_0based < len(rows):
                row = rows[row_idx_0based]
                if batch_col < len(row):
                    val = row[batch_col]
                    if val is not None:
                        val_str = str(val).strip()
                        if val_str and val_str not in IGNORED_VALUES and val_str != label:
                            if key == 'is_rerun':
                                meta[key] = (val_str == '是')
                            else:
                                meta[key] = val_str

        # ── 策略2：跨区块匹配 ────────────────────────────────
        # 条件为空，且批次在左侧批次区（< 54），尝试从第二区块获取
        if not meta.get('conditions') and batch_col < 54 and rows and len(rows) > 1:
            batch_val = rows[0][batch_col] if batch_col < len(rows[0]) else None
            if batch_val:
                # 找 rows[0] 中第一个批次值的位置 → 第一区块起点
                first_batch_col = None
                for ci in range(1, len(rows[0])):
                    if extract_batches_from_cell(rows[0][ci]):
                        first_batch_col = ci
                        break
                if first_batch_col is not None:
                    # 两批次区块之间偏移约 54 列
                    second_block_start = first_batch_col + 54
                    if second_block_start < len(rows[0]):
                        # 在第二区块范围内搜索同一批次值
                        for ci in range(second_block_start, min(second_block_start + 72, len(rows[0]))):
                            if rows[0][ci] == batch_val:
                                # 找到同一批次在第二区块的位置，用那里的条件/取样时间
                                for row_idx_0based, key, label in meta_row_keys:
                                    if key in ('conditions', 'placement', 'sampling_time'):
                                        if row_idx_0based < len(rows):
                                            row = rows[row_idx_0based]
                                            if ci < len(row):
                                                val = row[ci]
                                                if val is not None:
                                                    val_str = str(val).strip()
                                                    if val_str and val_str not in IGNORED_VALUES and val_str != label:
                                                        if key == 'is_rerun':
                                                            meta[key] = (val_str == '是')
                                                        else:
                                                            meta[key] = val_str
                                break

        return meta
