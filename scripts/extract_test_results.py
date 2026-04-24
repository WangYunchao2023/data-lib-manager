#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
检测结果数值提取器 (extract_test_results.py)
版本: 1.0.0
日期: 2026-04-24

功能:
  - 从 Excel/xlsm 文件中提取检测结果数值
  - 构建结构化检测结果表：批号 × 检测项 × 结果值 × 条件 × 日期
  - 输出供 AI 检索用的结构化 JSON
"""

import os
import re
import json
from datetime import datetime
from pathlib import Path

# ─────────────────────────────────────────────
# 配置
# ─────────────────────────────────────────────
# 数值型检测项（直接提取报告值）
NUMERIC_TEST_ITEMS = {
    '最大未知单杂', '总杂', '杂质M', '杂质J', '杂质K',
    '单个最大杂质', '总杂质', '杂质A', '杂质B',
}
# 文本型检测项（保留原值）
TEXT_TEST_ITEMS = {
    '有关物质', '含量', 'pH值', '渗透压', '装量',
    '性状', '颜色', '澄明度', '可见异物', '不溶性微粒',
}

# ─────────────────────────────────────────────
# 工具函数
# ─────────────────────────────────────────────
def is_number(val):
    try:
        float(val)
        return True
    except (TypeError, ValueError):
        return False

def clean_number(val):
    """提取数值，忽略'忽略不计'等文本"""
    if val is None:
        return None
    if isinstance(val, (int, float)):
        return round(float(val), 4)
    val = str(val).strip()
    if val in ('忽略不计', 'N/A', '—', '-', '', 'None'):
        return 0.0
    try:
        return round(float(val), 4)
    except ValueError:
        return None

# ─────────────────────────────────────────────
# Excel 宽表解析
# ─────────────────────────────────────────────
def parse_wide_format(ws):
    """
    解析宽表格式 Excel（跟检数据汇总表）
    结构：每3列为一组（相对保留时间, 峰面积, 含量），
          第一列有批号名，其余两列同组批号的对应位置为None
    返回：(batch_col_map, all_rows)
      batch_col_map: {batch_id: first_col_index}  # 0-based
      all_rows: {row_idx_1based: [values...]}  # 只保留第一列非空的行
    """
    max_row = ws.max_row
    max_col = ws.max_column

    if max_row < 2 or max_col < 4:
        return {}, {}

    # 一次性读全部数据
    raw = []
    for row in ws.iter_rows(min_row=1, max_row=max_row, values_only=True):
        raw.append(list(row))

    # 第一行：批号行
    batch_row = raw[0]  # 0-indexed row 0

    # 每3列一组：找出所有批号列（只取每组第1列，值非空的）
    batch_col_map = {}  # batch_id -> first_col_index (0-based)
    col = 1  # 跳过第一列（行标签列）
    while col < max_col:
        cell_val = batch_row[col] if col < len(batch_row) else None
        if cell_val and str(cell_val).strip() and str(cell_val).strip() != '批号':
            batch_id = str(cell_val).strip()
            batch_col_map[batch_id] = col  # 0-based column index
        col += 3  # 跳到下一组

    # 收集所有行（只要第一列非空）
    all_rows = {}
    for row_idx_1based, row in enumerate(raw, start=1):
        if row and row[0] is not None and str(row[0]).strip():
            all_rows[row_idx_1based] = row

    return batch_col_map, all_rows

def extract_results_from_worksheet(ws, file_path, batch_override=None):
    """
    从单个工作表提取检测结果
    每3列为一组batch，列0=相对保留时间，列1=峰面积，列2=含量
    报告值行紧跟在数据行后面（同行号+1）
    """
    results = []
    batch_col_map, all_rows = parse_wide_format(ws)
    if not batch_col_map or not all_rows:
        return results

    # 收集元数据（考察条件、检测日期等），绑定到每个batch
    # 靠前几行是元数据行
    meta = {batch: {} for batch in batch_col_map}
    row_idx_list = sorted(all_rows.keys())

    for row_idx in row_idx_list[:7]:  # 前7行是元数据（row1-7），row8为空跳过
        row = all_rows[row_idx]
        label = str(row[0]).strip() if row[0] else ''
        if label not in ('考察条件', '放置方式', '取样时间', '检测日期', '是否复测', '序列号'):
            continue
        # 每组3列，含量列在偏移+2处
        for batch_id, first_col in batch_col_map.items():
            val = row[first_col + 2] if (first_col + 2) < len(row) else None
            if val is None:
                val = row[first_col] if first_col < len(row) else None
            if val and str(val).strip():
                meta[batch_id][label] = str(val).strip()

    # 提取数值结果（row_idx >= 8，跳过空行，从row9=最大未知单杂开始）
    for row_idx in row_idx_list[7:]:  # 数据行从第9行开始
        row = all_rows[row_idx]
        label = str(row[0]).strip() if row[0] else ''

        if label not in NUMERIC_TEST_ITEMS:
            continue

        # 找紧随其后的"报告值"行
        report_row_idx = row_idx + 1
        if report_row_idx not in all_rows:
            continue
        report_row = all_rows[report_row_idx]
        if str(report_row[0]).strip() != '报告值':
            continue

        # 遍历每个batch
        for batch_id, first_col in batch_col_map.items():
            val_col = first_col + 2  # 含量列相对偏移
            raw_val_raw = row[val_col] if val_col < len(row) else None
            report_val_raw = report_row[val_col] if val_col < len(report_row) else None

            report_val = clean_number(report_val_raw)
            if report_val is None:
                continue

            # 提取子批次（如 LMS002-260401-05 → 260401-05）
            sub_batch = batch_id
            if '-' in batch_id:
                parts = batch_id.split('-')
                if len(parts) >= 2:
                    sub_batch = '-'.join(parts[1:])

            m = meta.get(batch_id, {})

            result_entry = {
                "batch": batch_id,
                "sub_batch": sub_batch,
                "test_item": label,
                "report_value": report_val,
                "raw_value": clean_number(raw_val_raw),
                "unit": "%",
                "conditions": m.get('考察条件'),
                "sampling_time": m.get('取样时间'),
                "test_date": m.get('检测日期'),
                "is_rerun": m.get('是否复测') == '是',
                "source_file": file_path,
            }
            results.append(result_entry)

    return results

# ─────────────────────────────────────────────
# 主提取流程
# ─────────────────────────────────────────────
def extract_file(filepath):
    """提取单个文件的检测结果"""
    ext = os.path.splitext(filepath)[1].lower()
    if ext not in ('.xlsx', '.xlsm', '.xls'):
        return []

    results = []
    try:
        import openpyxl
        wb = openpyxl.load_workbook(filepath, read_only=True, data_only=True)
        for ws_name in wb.sheetnames:
            ws = wb[ws_name]
            file_results = extract_results_from_worksheet(ws, filepath)
            results.extend(file_results)
        wb.close()
    except Exception as e:
        print(f"提取失败 {filepath}: {e}")

    return results

def build_structured_results(filepaths):
    """
    从多个文件构建结构化检测结果
    返回: {batch: {test_item: [result entries]}}
    """
    structured = {}  # batch -> test_item -> [results]

    for fp in filepaths:
        results = extract_file(fp)
        for r in results:
            batch = r.get('batch')
            test_item = r.get('test_item')
            if not batch or not test_item:
                continue
            if batch not in structured:
                structured[batch] = {}
            if test_item not in structured[batch]:
                structured[batch][test_item] = []
            structured[batch][test_item].append(r)

    return structured

def format_results_text(structured):
    """将结构化结果格式化为可读文本（供AI直接使用）"""
    lines = []
    for batch in sorted(structured.keys()):
        lines.append(f"批号: {batch}")
        test_items = structured[batch]
        for item in sorted(test_items.keys()):
            entries = test_items[item]
            lines.append(f"  {item}:")
            # 按检测日期排序
            entries_sorted = sorted(entries, key=lambda x: x.get('test_date') or '')
            for e in entries_sorted:
                date = e.get('test_date', 'N/A')
                cond = e.get('conditions', '')
                cond_str = f" [{cond}]" if cond else ''
                rerun = ' [复检]' if e.get('is_rerun') else ''
                val = e.get('report_value', 'N/A')
                unit = e.get('unit', '%')
                sub = e.get('sub_batch', '')
                sub_str = f" (子批{sub})" if sub else ''
                lines.append(f"    {date}{cond_str}{rerun}{sub_str}: {val}{unit}")
        lines.append("")
    return '\n'.join(lines)

# ─────────────────────────────────────────────
# 扫描文件列表，构建结构化索引
# ─────────────────────────────────────────────
def scan_and_extract(entries):
    """
    根据 entries（扫描器的输出），
    提取所有 Excel 文件的检测结果，附加到 entries 中
    """
    excel_files = [e['file_path'] for e in entries if e.get('file_type') == 'excel']
    structured = build_structured_results(excel_files)
    text_summary = format_results_text(structured)
    return structured, text_summary

# ─────────────────────────────────────────────
# CLI
# ─────────────────────────────────────────────
if __name__ == "__main__":
    import argparse
    parser = argparse.ArgumentParser(description='提取检测结果数值')
    parser.add_argument('--file', type=str, help='单个文件路径')
    parser.add_argument('--dir', type=str, help='目录（扫描所有Excel）')
    parser.add_argument('--index', type=str, help='使用现有索引文件')
    args = parser.parse_args()

    files = []
    if args.file:
        files = [args.file]
    elif args.dir:
        from pathlib import Path
        files = list(Path(args.dir).rglob('*.xlsx')) + list(Path(args.dir).rglob('*.xlsm'))
        files = [str(f) for f in files]
    elif args.index:
        import json
        with open(args.index) as f:
            data = json.load(f)
        files = [e['file_path'] for e in data.get('entries', []) if e.get('file_type') == 'excel']
    else:
        print("请指定 --file 或 --dir 或 --index")
        sys.exit(1)

    print(f"处理 {len(files)} 个文件...")
    structured = build_structured_results(files)
    text_summary = format_results_text(structured)
    print(text_summary)

    # 输出 JSON 备查
    index_file = "/home/wangyc/Documents/工作/0 库/药品数据信息库/test_results.json"
    os.makedirs(os.path.dirname(index_file), exist_ok=True)
    with open(index_file, 'w', encoding='utf-8') as f:
        json.dump(structured, f, ensure_ascii=False, indent=2)
    print(f"\n结构化数据已保存: {index_file}")