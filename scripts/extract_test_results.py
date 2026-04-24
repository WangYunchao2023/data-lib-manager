#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
检测结果数值提取器 - 通用版 v2 (extract_test_results.py)
版本: 2.0.0
日期: 2026-04-24

设计思路：
  批号是药品数据的唯一锚点。无论Excel格式多么多样，
  只要找到批号，检测结果/条件/日期等信息一定在其附近。
  已知格式 → 精确提取；未知格式 → 批号锚定兜底。

性能优化：
  - 使用 iter_rows 批量读取全表（避免逐格 openpyxl 访问 O(n) 瓶颈）
  - 扫描限制：max_row=500, max_col=200（覆盖99%场景）
"""

import os
import re
import json
from collections import defaultdict

# ─────────────────────────────────────────────
# 配置
# ─────────────────────────────────────────────
# 优先精确匹配子批次号（如 LMS002-260401-05），再fallback到通用批号模式
SUB_BATCH_PATTERN = re.compile(r'LMS\d{3}-\d{6}(?:-\d{2})?', re.IGNORECASE)

BATCH_PATTERN = re.compile(
    r'(?<!\d)([A-Z]{2,}\d{3,}|[A-Z]+\d{2,}|[a-zA-Z]{2,}\d{3,}|LOT[_#\-]?\w+|批号[_#]?\w+)(?![0-9]{2,})',
    re.IGNORECASE
)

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

# ─────────────────────────────────────────────
# 工具函数
# ─────────────────────────────────────────────
def col_to_letter(col_idx_1based):
    result = ""
    while col_idx_1based > 0:
        col_idx_1based, remainder = divmod(col_idx_1based - 1, 26)
        result = chr(65 + remainder) + result
    return result

def cell_ref(row_1based, col_1based):
    return f"{col_to_letter(col_1based)}{row_1based}"

def clean_numeric(val):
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

def extract_batches_from_cell(cell_val):
    """两-pass批号提取：优先精确子批次号，其次通用模式"""
    if not cell_val:
        return []
    text = str(cell_val).strip()
    # Pass 1: exact sub-batch match (优先完整匹配)
    exact = SUB_BATCH_PATTERN.findall(text)
    if exact:
        return exact
    # Pass 2: generic batch pattern
    generic = BATCH_PATTERN.findall(text)
    return [m for m in generic if len(m) >= 4]

def label_canonical(label):
    if not label:
        return ''
    s = str(label).strip()
    s = re.sub(r'\s*\(.*?\)', '', s)
    s = re.sub(r'\s*\[.*?\]', '', s)
    s = re.sub(r'报告值$', '', s)
    return s.strip()

def infer_unit(test_item):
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

# ─────────────────────────────────────────────
# 格式检测
# ─────────────────────────────────────────────
def detect_format_type(ws):
    """检测工作表格式：'wide' | 'narrow' | 'sequence' | 'unknown'"""
    max_row = min(ws.max_row, 50)
    max_col = min(ws.max_column, 100)
    if max_row < 2 or max_col < 2:
        return 'unknown'

    # 读前20行前10列做采样
    sample = []
    for row in ws.iter_rows(min_row=1, max_row=min(max_row, 20),
                             min_col=1, max_col=min(max_col, 10), values_only=True):
        sample.append(list(row))

    # 宽表特征：第一行有 >= 2 个批号
    first_row = sample[0]
    batch_count = sum(1 for c in range(1, len(first_row))
                      if extract_batches_from_cell(first_row[c]))
    if batch_count >= 2:
        return 'wide'

    # 窄表特征：第一列有 >= 3 个批号
    first_col_count = sum(1 for r in range(1, min(len(sample), 30))
                          if sample[r-1] and extract_batches_from_cell(sample[r-1][0]))
    if first_col_count >= 3:
        return 'narrow'

    return 'unknown'

# ─────────────────────────────────────────────
# 精确提取：宽表格式
# ─────────────────────────────────────────────
def extract_wide(ws, file_path):
    """
    宽表格式：每个子批次号对应一列，支持多组重复（如 3×18 组，每组 18 批次）
    元数据从批次所在列的同一行同列读取；数据值从 batch_col+2 含量列读取
    """
    results = defaultdict(lambda: defaultdict(list))
    max_row = min(ws.max_row, 500)
    max_col = min(ws.max_column, 200)

    all_rows = []
    for row in ws.iter_rows(min_row=1, max_row=max_row,
                             min_col=1, max_col=max_col, values_only=True):
        all_rows.append(list(row))

    nrows = len(all_rows)
    if nrows < 2:
        return {}

    first_row = all_rows[0]

    # 第一步：收集 ALL 列位置（每个批次可能多次出现）
    # batch_col_map: {batch_id: [col0, col1, ...]}  0-based
    batch_col_map = defaultdict(list)
    for col in range(1, len(first_row)):
        cell_val = first_row[col]
        if cell_val:
            batches = extract_batches_from_cell(cell_val)
            for b in batches:
                batch_col_map[b].append(col)

    if not batch_col_map:
        return {}

    # 第二步：数据行（跳过前7行元数据 + 跳过空行）
    if nrows <= 7:
        return {}

    data_start = 7
    for row_idx in range(data_start, nrows):
        row = all_rows[row_idx]
        label = str(row[0]).strip() if row[0] else ''
        if not label or label in (*METADATA_LABELS, '报告值', 'None', ''):
            continue

        is_report_row = False
        if row_idx + 1 < nrows:
            next_label = str(all_rows[row_idx + 1][0]).strip() if all_rows[row_idx + 1][0] else ''
            is_report_row = (next_label == '报告值')

        is_numeric = label in NUMERIC_TEST_ITEMS or re.match(r'其他单个杂质\d+', label) is not None

        # 对每批次列集合中的每一列都建立独立条目
        for batch_id, batch_cols in batch_col_map.items():
            for batch_col in batch_cols:
                m = {}
                sub = batch_id.split('-', 1)[-1] if '-' in batch_id else batch_id

                if is_numeric:
                    val_col = batch_col + 2  # 含量列偏移
                    raw_val = row[val_col] if val_col < len(row) else None
                    raw_num = clean_numeric(raw_val)

                    if is_report_row and raw_num is not None:
                        report_row = all_rows[row_idx + 1]
                        report_val = clean_numeric(report_row[val_col] if val_col < len(report_row) else None)
                        if report_val is not None:
                            # 尝试从批次列所在列读元数据（宽表惯例）
                            cond = None
                            date = None
                            rerun = False
                            if batch_col < len(all_rows[1]):
                                cond = all_rows[1][batch_col]
                            if batch_col < len(all_rows[4]):
                                date = all_rows[4][batch_col]
                            if batch_col < len(all_rows[5]):
                                rerun = (str(all_rows[5][batch_col]).strip() == '是') if all_rows[5][batch_col] else False
                            results[batch_id][label].append({
                                "report_value": report_val,
                                "raw_value": raw_num,
                                "unit": "%",
                                "conditions": str(cond).strip() if cond else None,
                                "sampling_time": str(all_rows[3][batch_col]).strip() if batch_col < len(all_rows[3]) and all_rows[3][batch_col] else None,
                                "test_date": str(date).strip() if date else None,
                                "is_rerun": rerun,
                                "source_cell": cell_ref(row_idx + 2, val_col + 1),
                                "source_file": file_path,
                                "sub_batch": sub,
                            })
                else:
                    # 其他单个杂质等数值型数据从 batch_col+2 含量列读取
                    val_col = batch_col + 2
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




# ─────────────────────────────────────────────
# 精确提取：窄表格式
# ─────────────────────────────────────────────
def extract_narrow(ws, file_path):
    """窄表格式：第一列是批号（或标签），其它列是检测项横向展开"""
    results = defaultdict(lambda: defaultdict(list))
    max_row = min(ws.max_row, 500)
    max_col = min(ws.max_column, 200)

    all_rows = []
    for row in ws.iter_rows(min_row=1, max_row=max_row,
                             min_col=1, max_col=max_col, values_only=True):
        all_rows.append(list(row))

    if not all_rows:
        return {}

    header_row = all_rows[0]

    # 找批号列（第一列含批号）
    batch_row_map = {}
    for r_idx in range(1, min(len(all_rows), 50)):
        if r_idx >= len(all_rows):
            break
        cell_val = all_rows[r_idx][0]
        batches = extract_batches_from_cell(cell_val)
        for b in batches:
            if b not in batch_row_map:
                batch_row_map[b] = r_idx

    if not batch_row_map:
        return {}

    for batch_id, batch_row_idx in batch_row_map.items():
        row = all_rows[batch_row_idx]
        sub = batch_id.split('-', 1)[-1] if '-' in batch_id else batch_id
        for col_idx in range(1, min(len(row), max_col)):
            val = row[col_idx]
            if val is None or str(val).strip() == '':
                continue
            header = str(header_row[col_idx]).strip() if col_idx < len(header_row) else f'col{col_idx+1}'
            val_str = str(val).strip()
            if val_str in IGNORED_VALUES:
                continue
            item = label_canonical(header)
            num_val = clean_numeric(val)
            if num_val is not None:
                results[batch_id][item].append({
                    "value": num_val,
                    "unit": infer_unit(item),
                    "source_cell": cell_ref(batch_row_idx + 1, col_idx + 1),
                    "source_file": file_path,
                    "sub_batch": sub,
                })
            else:
                results[batch_id][item].append({
                    "value": val_str,
                    "source_cell": cell_ref(batch_row_idx + 1, col_idx + 1),
                    "source_file": file_path,
                    "sub_batch": sub,
                })

    return dict(results)


# ─────────────────────────────────────────────
# 通用兜底：批号锚定扫描
# ─────────────────────────────────────────────
def extract_batch_anchored(ws, file_path):
    """批号锚定扫描（优化版）：用 iter_rows 批量读取"""
    results = defaultdict(lambda: defaultdict(list))
    max_row = min(ws.max_row, 500)
    max_col = min(ws.max_column, 200)

    all_rows = []
    for row in ws.iter_rows(min_row=1, max_row=max_row,
                             min_col=1, max_col=max_col, values_only=True):
        all_rows.append(list(row))

    nrows = len(all_rows)
    if nrows == 0:
        return {}

    # 全表扫描找批号锚点
    batch_anchor_map = {}
    for r_idx, row in enumerate(all_rows):
        for c_idx, cell_val in enumerate(row):
            if cell_val is None:
                continue
            for b in extract_batches_from_cell(cell_val):
                if b not in batch_anchor_map:
                    batch_anchor_map[b] = (r_idx, c_idx)

    if not batch_anchor_map:
        return {}

    ncols = max(len(r) for r in all_rows) if all_rows else 0

    for batch_id, (anchor_row, anchor_col) in batch_anchor_map.items():
        sub = batch_id.split('-', 1)[-1] if '-' in batch_id else batch_id

        # 同行向右
        for c_offset in range(1, min(20, ncols - anchor_col)):
            val_col = anchor_col + c_offset
            test_item_name = None
            if anchor_row > 0 and val_col < len(all_rows[anchor_row - 1]):
                hdr = all_rows[anchor_row - 1][val_col]
                test_item_name = label_canonical(str(hdr) if hdr else '')

            val = all_rows[anchor_row][val_col] if anchor_row < nrows else None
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

        # 列向上
        for r_offset in range(1, min(10, anchor_row + 1)):
            val_row = anchor_row - r_offset
            if val_row < 0:
                break
            label_val = all_rows[val_row][0] if val_row < nrows and len(all_rows[val_row]) > 0 else None
            label_str = str(label_val).strip() if label_val else ''
            if not label_str:
                continue
            label_canon = label_canonical(label_str)
            if not label_canon:
                continue

            meta_val = None
            if anchor_col < len(all_rows[val_row]):
                meta_val = all_rows[val_row][anchor_col]
            if meta_val is None and anchor_col + 2 < ncols:
                meta_val = all_rows[val_row][anchor_col + 2]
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

        # 列向下
        for r_offset in range(1, min(30, nrows - anchor_row)):
            val_row = anchor_row + r_offset
            if val_row >= nrows:
                break
            val = all_rows[val_row][anchor_col] if anchor_col < len(all_rows[val_row]) else None
            if val is None:
                continue
            val_str = str(val).strip()
            if not val_str:
                continue

            label_val = all_rows[val_row][0] if val_row < nrows and len(all_rows[val_row]) > 0 else None
            label_str = str(label_val).strip() if label_val else ''
            label_canon = label_canonical(label_str)

            if label_canon in METADATA_LABELS:
                continue
            num_val = clean_numeric(val)
            if num_val is not None:
                if label_canon and label_canon not in ('批号', ''):
                    results[batch_id][label_canon].append({
                        "value": num_val,
                        "unit": infer_unit(label_canon),
                        "source_cell": cell_ref(val_row + 1, anchor_col + 1),
                        "source_file": file_path,
                        "sub_batch": sub,
                        "method": "down",
                    })

    return dict(results)


# ─────────────────────────────────────────────
# 主提取流程
# ─────────────────────────────────────────────
def extract_file(filepath):
    """提取单个文件所有工作表"""
    ext = os.path.splitext(filepath)[1].lower()
    if ext not in ('.xlsx', '.xlsm', '.xls'):
        return {}

    all_results = defaultdict(lambda: defaultdict(list))

    try:
        import openpyxl
        wb = openpyxl.load_workbook(filepath, read_only=True, data_only=True)
        for ws_name in wb.sheetnames:
            ws = wb[ws_name]
            fmt = detect_format_type(ws)

            if fmt == 'wide':
                file_results = extract_wide(ws, filepath)
            elif fmt == 'narrow':
                file_results = extract_narrow(ws, filepath)
            else:
                file_results = extract_batch_anchored(ws, filepath)

            for batch_id, item_map in file_results.items():
                for item_name, entries in item_map.items():
                    all_results[batch_id][item_name].extend(entries)

        wb.close()
    except Exception as e:
        print(f"提取失败 {filepath}: {e}", flush=True)

    return dict(all_results)


def build_structured_results(filepaths):
    """从多个文件构建结构化检测结果"""
    structured = defaultdict(lambda: defaultdict(list))
    for fp in filepaths:
        file_results = extract_file(fp)
        for batch_id, item_map in file_results.items():
            for item_name, entries in item_map.items():
                structured[batch_id][item_name].extend(entries)
    return dict(structured)


def deduplicate_results(structured):
    """去重：同一检测项取最新一条，保留全部原始记录"""
    deduped = {}
    for batch_id, item_map in structured.items():
        deduped[batch_id] = {}
        for item_name, entries in item_map.items():
            if not entries:
                continue
            dated = [e for e in entries if e.get('test_date')]
            rest = [e for e in entries if not e.get('test_date')]
            if dated:
                best = sorted(dated, key=lambda x: x.get('test_date', ''), reverse=True)[0].copy()
            else:
                best = entries[0].copy()
            best['_all'] = entries
            deduped[batch_id][item_name] = best
    return deduped


def format_results_text(structured, max_batches=5, max_items=8):
    lines = []
    for batch_id in sorted(structured.keys())[:max_batches]:
        item_map = structured[batch_id]
        lines.append(f"批号: {batch_id}")
        for item in sorted(item_map.keys())[:max_items]:
            entries = item_map[item]
            if not entries:
                continue
            entry = entries[-1] if isinstance(entries, list) else entries
            val = entry.get('value') or entry.get('report_value', 'N/A')
            unit = entry.get('unit', '')
            date = entry.get('test_date', '')
            cond = entry.get('conditions', '')
            cond_str = f" [{cond}]" if cond else ''
            date_str = f" {date}" if date else ''
            lines.append(f"  {item}: {val}{unit}{date_str}{cond_str}")
        if len(item_map) > max_items:
            lines.append(f"  ... (共 {len(item_map)} 个检测项)")
        lines.append("")
    return '\n'.join(lines)


# ─────────────────────────────────────────────
# CLI
# ─────────────────────────────────────────────
if __name__ == "__main__":
    import argparse
    import sys as _sys
    parser = argparse.ArgumentParser(description='通用检测结果提取器 v2')
    parser.add_argument('--file', type=str, help='单个文件')
    parser.add_argument('--dir', type=str, help='目录')
    parser.add_argument('--index', type=str, help='使用现有索引文件')
    parser.add_argument('--deduplicate', action='store_true', help='去重+规范化')
    args = parser.parse_args()

    files = []
    if args.file:
        files = [args.file]
    elif args.dir:
        from pathlib import Path
        files = [str(f) for f in Path(args.dir).rglob('*.xlsx')]
        files += [str(f) for f in Path(args.dir).rglob('*.xlsm')]
    elif args.index:
        import json
        with open(args.index) as f:
            data = json.load(f)
        files = [e['file_path'] for e in data.get('entries', [])
                 if e.get('file_type') == 'excel']
    else:
        print("请指定 --file 或 --dir 或 --index")
        _sys.exit(1)

    print(f"处理 {len(files)} 个文件...", flush=True)
    structured = build_structured_results(files)

    if args.deduplicate:
        structured = deduplicate_results(structured)
        print(f"\n去重后 ({len(structured)} 个批号):")
    else:
        print(f"\n原始提取 ({len(structured)} 个批号):")

    print(format_results_text(structured))

    out_file = "/home/wangyc/Documents/工作/0 库/药品数据信息库/test_results.json"
    os.makedirs(os.path.dirname(out_file), exist_ok=True)
    with open(out_file, 'w', encoding='utf-8') as f:
        json.dump(structured, f, ensure_ascii=False, indent=2)
    print(f"已保存: {out_file}")
