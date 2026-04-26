#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
通用批号锚定提取器 (generic_extractor.py)
版本: 2.1.0
日期: 2026-04-26

兜底策略：
  当所有专用提取器都无法识别格式时，使用批号锚定扫描。
  遍历全表找批号单元格，以批号为锚点向四周（行/列方向）
  提取检测数值和元信息。

适用场景：
  - 格式未知的新检测项汇总表
  - 非标准宽/窄表布局
  - 单批次或多批次混排的罕见格式
"""

import re
from collections import defaultdict

from .base import (
    BaseExtractor,
    cell_ref, clean_numeric, label_canonical, infer_unit,
    extract_batches_from_cell,
    NUMERIC_TEST_ITEMS, METADATA_LABELS, IGNORED_VALUES,
)


class GenericExtractor(BaseExtractor):
    """
    通用批号锚定提取器。
    尝试从任意位置找到批号，以批号为锚点向四周扫描提取数据。
    """

    name = "generic"

    def detect(self, ws, rows) -> bool:
        """
        只要工作表中有批号，就尝试用通用锚定方式提取。
        这是最后兜底，任何表都可以尝试。
        """
        if not rows:
            return False
        for row in rows:
            for cell_val in row:
                if extract_batches_from_cell(cell_val):
                    return True
        return False

    def extract(self, ws, rows: list, file_path: str) -> dict:
        results = defaultdict(lambda: defaultdict(list))
        nrows = len(rows)
        if nrows == 0:
            return {}

        ncols = max(len(r) for r in rows) if rows else 0

        # 全表扫描找批号锚点
        batch_anchor_map = {}
        for r_idx, row in enumerate(rows):
            for c_idx, cell_val in enumerate(row):
                if cell_val is None:
                    continue
                for b in extract_batches_from_cell(cell_val):
                    if b not in batch_anchor_map:
                        batch_anchor_map[b] = (r_idx, c_idx)

        if not batch_anchor_map:
            return {}

        for batch_id, (anchor_row, anchor_col) in batch_anchor_map.items():
            sub = batch_id.split('-', 1)[-1] if '-' in batch_id else batch_id

            # ── 策略1：向右扫描（横向时间序列）─────────────────
            for c_offset in range(1, min(20, ncols - anchor_col)):
                val_col = anchor_col + c_offset
                test_item_name = None
                if anchor_row > 0 and val_col < len(rows[anchor_row - 1]):
                    hdr = rows[anchor_row - 1][val_col]
                    test_item_name = label_canonical(str(hdr) if hdr else '')

                val = rows[anchor_row][val_col] if anchor_row < nrows else None
                if val is None:
                    break
                val_str = str(val).strip()
                if not val_str or val_str in IGNORED_VALUES:
                    break

                num_val = clean_numeric(val)
                if num_val is not None:
                    if test_item_name and test_item_name not in METADATA_LABELS and test_item_name:
                        results[batch_id][test_item_name].append({
                            "value": num_val,
                            "unit": infer_unit(test_item_name),
                            "source_cell": cell_ref(anchor_row + 1, val_col + 1),
                            "source_file": file_path,
                            "sub_batch": sub,
                            "method": "right",
                        })
                else:
                    item = label_canonical(val_str)
                    if item in METADATA_LABELS or c_offset <= 2:
                        results[batch_id][item].append({
                            "value": val_str,
                            "source_cell": cell_ref(anchor_row + 1, val_col + 1),
                            "source_file": file_path,
                            "sub_batch": sub,
                            "method": "right",
                        })

            # ── 策略2：列向上（读取元信息）────────────────────
            for r_offset in range(1, min(10, anchor_row + 1)):
                val_row = anchor_row - r_offset
                if val_row < 0:
                    break
                label_val = rows[val_row][0] if val_row < nrows and len(rows[val_row]) > 0 else None
                label_str = str(label_val).strip() if label_val else ''
                if not label_str:
                    continue
                label_canon = label_canonical(label_str)
                if not label_canon:
                    continue

                meta_val = None
                if anchor_col < len(rows[val_row]):
                    meta_val = rows[val_row][anchor_col]
                if meta_val is None and anchor_col + 2 < ncols:
                    meta_val = rows[val_row][anchor_col + 2]
                if meta_val is None:
                    continue
                meta_str = str(meta_val).strip()
                if not meta_str or meta_str in IGNORED_VALUES:
                    continue

                if label_canon in METADATA_LABELS:
                    results[batch_id][label_canon].append({
                        "value": meta_str,
                        "source_cell": cell_ref(val_row + 1, anchor_col + 1),
                        "source_file": file_path,
                        "sub_batch": sub,
                        "method": "up",
                    })
                elif label_canon in NUMERIC_TEST_ITEMS:
                    num_val = clean_numeric(meta_val)
                    if num_val is not None:
                        results[batch_id][label_canon].append({
                            "value": num_val,
                            "unit": infer_unit(label_canon),
                            "source_cell": cell_ref(val_row + 1, anchor_col + 1),
                            "source_file": file_path,
                            "sub_batch": sub,
                            "method": "up",
                        })

            # ── 策略3：列向下（读取数值）──────────────────────
            for r_offset in range(1, min(30, nrows - anchor_row)):
                val_row = anchor_row + r_offset
                if val_row >= nrows:
                    break
                val = rows[val_row][anchor_col] if anchor_col < len(rows[val_row]) else None
                if val is None:
                    continue
                val_str = str(val).strip()
                if not val_str:
                    continue

                label_val = rows[val_row][0] if val_row < nrows and len(rows[val_row]) > 0 else None
                label_str = str(label_val).strip() if label_val else ''
                label_canon = label_canonical(label_str)

                num_val = clean_numeric(val)
                if num_val is not None:
                    item_name = label_canon if label_canon and label_canon not in METADATA_LABELS else infer_unit(val_str)
                    if label_canon and label_canon not in METADATA_LABELS:
                        results[batch_id][label_canon].append({
                            "value": num_val,
                            "unit": infer_unit(label_canon),
                            "source_cell": cell_ref(val_row + 1, anchor_col + 1),
                            "source_file": file_path,
                            "sub_batch": sub,
                            "method": "down",
                        })
                else:
                    val_str_clean = label_canonical(val_str)
                    if val_str_clean in METADATA_LABELS and val_str_clean:
                        results[batch_id][val_str_clean].append({
                            "value": val_str,
                            "source_cell": cell_ref(val_row + 1, anchor_col + 1),
                            "source_file": file_path,
                            "sub_batch": sub,
                            "method": "down",
                        })

        return dict(results)
