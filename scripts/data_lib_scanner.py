#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
药品数据信息库扫描器 (data_lib_scanner.py)
版本: 2.1.0
日期: 2026-04-25

功能:
  - 全量/增量扫描药品数据信息库
  - 双层索引：区分 raw（原始数据）vs derived（汇总/处理后数据）
  - 按文件类型调用对应解析器提取元数据
  - 构建以批号为枢纽的全局索引
  - 生成 graphify 图谱作业

data_type 判断规则：
  raw   — 原始信息、原始数据，如原始数据文件夹下的文件、仪器输出等
  derived — 经提取、汇总、处理后的数据，如汇总表、索引JSON、统计报告等
"""

import os
import sys
import json
import hashlib
import re
from datetime import datetime
from pathlib import Path

# ─────────────────────────────────────────────
# 配置
# ─────────────────────────────────────────────
KB_ROOT = "/home/wangyc/Documents/工作/0 库/药品数据信息库"
INDEX_FILE = os.path.join(KB_ROOT, "data_index.json")
JOB_QUEUE_DIR = os.path.join(os.path.dirname(__file__), "..", "jobs")
GRAPHIFY_JOB_SCRIPT = os.path.join(os.path.dirname(__file__), "graphify_job.py")

# 批次号特征：字母开头 + 数字，或纯数字（6位以上）+ 字母
BATCH_PATTERN = re.compile(
    r'(?<!\d)([A-Z]{2,}\d{3,}|[A-Z]+\d{2,}|[a-zA-Z]{2,}\d{3,}|LOT[_\-]?\d+|批号[_\s]?\w+)(?!\d)',
    re.IGNORECASE
)

SUPPORTED_EXTENSIONS = {
    '.xlsx': 'excel', '.xlsm': 'excel', '.xls': 'excel',
    '.pdf': 'pdf', '.docx': 'docx', '.doc': 'docx',
    '.pptx': 'ppt', '.ppt': 'ppt',
    '.json': 'json', '.csv': 'csv',
    '.txt': 'text', '.md': 'markdown',
}

# 索引自身产物，不应被索引
EXCLUDED_BASENAMES = {
    'data_index.json', 'test_results.json', 'guidance_index.json',
    'graph.json', 'graph_cache.json',
}

# ─────────────────────────────────────────────
# data_type 判断规则
# ─────────────────────────────────────────────
# 路径/目录名中含以下关键词 → raw（原始数据）
RAW_PATH_KEYWORDS = [
    '原始数据', 'raw data', 'raw_data', '原始记录',
    '仪器输出', 'instrument', 'raw', '未经处理',
]
# 文件名中含以下关键词 → derived（汇总/处理后）
DERIVED_FILENAME_KEYWORDS = [
    '汇总', '总结', '统计', '报告', '分析',
    '索引', 'index', 'registry', 'catalog',
    '对比', 'comparison', '汇总表', '总表',
]
# 文件扩展名为以下 → derived（结构化衍生数据）
DERIVED_EXTENSIONS = {'.json', '.csv'}

def detect_data_type(filepath):
    """
    判断文件是 raw（原始数据）还是 derived（汇总/处理后数据）。
    规则优先级：
      1. 路径中含 RAW_PATH_KEYWORDS → raw
      2. 父目录名含 RAW_PATH_KEYWORDS → raw
      3. 文件名含 DERIVED_FILENAME_KEYWORDS → derived
      4. 扩展名为 DERIVED_EXTENSIONS（json/csv）→ derived
      5. 其他情况默认 derived（便于默认检索行为正确）
    """
    rel = os.path.relpath(filepath, KB_ROOT)
    parts = rel.replace('\\', '/').split('/')
    filename = os.path.basename(filepath)

    # 1. 检查路径关键词
    path_lower = rel.replace('\\', '/').lower()
    for kw in RAW_PATH_KEYWORDS:
        if kw.lower() in path_lower:
            return 'raw'

    # 2. 检查父目录名
    if len(parts) >= 2:
        parent_dir = parts[-2].lower()
        for kw in RAW_PATH_KEYWORDS:
            if kw.lower() in parent_dir:
                return 'raw'

    # 3. 检查文件名关键词
    fname_lower = filename.lower()
    for kw in DERIVED_FILENAME_KEYWORDS:
        if kw.lower() in fname_lower:
            return 'derived'

    # 4. 扩展名判断
    ext = os.path.splitext(filepath)[1].lower()
    if ext in DERIVED_EXTENSIONS:
        return 'derived'

    # 5. 默认 derived
    return 'derived'


# ─────────────────────────────────────────────
# 工具函数
# ─────────────────────────────────────────────
def log(msg):
    print(f"[{datetime.now().strftime('%H:%M:%S')}] {msg}", flush=True)

def compute_hash(filepath):
    h = hashlib.sha256()
    try:
        with open(filepath, 'rb') as f:
            for chunk in iter(lambda: f.read(8192), b''):
                h.update(chunk)
        return h.hexdigest()[:16]
    except Exception:
        return ""

def ensure_dir(path):
    os.makedirs(path, exist_ok=True)

def extract_batches_from_filename(filename):
    name = os.path.splitext(os.path.basename(filename))[0]
    matches = BATCH_PATTERN.findall(name)
    return list(set([m for m in matches if len(m) >= 4]))

def parse_drug_from_path(filepath):
    rel = os.path.relpath(filepath, KB_ROOT)
    parts = rel.split(os.sep)
    drug, product = None, None
    if len(parts) >= 2:
        study_type = parts[0]
        second_part = parts[1] if len(parts) > 1 else ''
        if study_type in ('跟检数据', '非临床研究', '申报沟通', '样品制备信息') and second_part:
            if '-' in second_part and not second_part.startswith('20'):
                drug, product = second_part.split('-', 1)
            else:
                drug = second_part
    return drug, product

def detect_excel_layout(ws):
    """
    检测 Excel 布局类型：
      wide     — 批号为列标题（横向展开），检测项为行
      narrow   — 批号为行第一列，检测项为列
      sequence — 序列号/时间序列纵向排列
      flat     — 简单行列，无明显结构
      unknown  — 无法判断
    """
    max_row = min(ws.max_row, 50)
    max_col = min(ws.max_column, 100)
    if max_row < 2 or max_col < 2:
        return 'unknown'

    sample = []
    for row in ws.iter_rows(min_row=1, max_row=min(max_row, 20),
                             min_col=1, max_col=min(max_col, 10), values_only=True):
        sample.append(list(row))

    # wide: 第一行有 >= 2 个批号
    first_row = sample[0]
    batch_col_count = sum(
        1 for c in range(1, len(first_row))
        if extract_batches_from_filename(str(first_row[c]) if first_row[c] else '')
    )
    if batch_col_count >= 2:
        return 'wide'

    # narrow: 第一列有 >= 3 个批号
    first_col_count = sum(
        1 for r in range(1, min(len(sample), 30))
        if sample[r-1] and extract_batches_from_filename(str(sample[r-1][0]) if sample[r-1][0] else '')
    )
    if first_col_count >= 3:
        return 'narrow'

    return 'flat'

# ─────────────────────────────────────────────
# 文件类型解析器
# ─────────────────────────────────────────────
def parse_excel_summary(filepath):
    """
    解析 Excel，返回 (summary, sheets_or_fields, layout_desc)
    summary: 人可读摘要
    sheets_or_fields: 工作表名列表或字段列表
    layout_desc: 布局描述（用于 derived 文件的 summary 增强）
    """
    try:
        import openpyxl
        wb = openpyxl.load_workbook(filepath, read_only=True, data_only=True)
        sheets = wb.sheetnames
        layout = 'unknown'
        col_headers = []

        # 取第一个工作表分析布局和列头
        if sheets:
            ws = wb[sheets[0]]
            layout = detect_excel_layout(ws)
            try:
                first_row = next(ws.iter_rows(min_row=1, max_row=1, values_only=True))
                col_headers = [str(c) if c else '' for c in first_row if c]
            except StopIteration:
                pass

        wb.close()

        layout_map = {
            'wide': '宽表（批号横向）',
            'narrow': '窄表（批号纵向）',
            'sequence': '序列（时间纵向）',
            'flat': '扁平结构',
            'unknown': '未知结构',
        }
        layout_desc = layout_map.get(layout, layout)
        summary_parts = [f"工作表: {', '.join(sheets)}"]
        if col_headers:
            summary_parts.append(f"列头: {', '.join(col_headers[:10])}")
        summary_parts.append(f"布局: {layout_desc}")
        return ' | '.join(summary_parts), sheets, layout_desc
    except Exception as e:
        return f"解析失败: {e}", [], 'error'

def parse_json_summary(filepath):
    try:
        with open(filepath, 'r', encoding='utf-8') as f:
            data = json.load(f)
        keys = list(data.keys()) if isinstance(data, dict) else []
        summary = f"字段: {', '.join(keys[:15])}"
        if 'cro_list' in data:
            summary += f" | CRO数量: {len(data.get('cro_list', {}))}"
        elif 'protocols' in data:
            summary += f" | 方案数: {len(data.get('protocols', {}))}"
        elif 'quotes' in data:
            summary += f" | 报价数: {len(data.get('quotes', {}))}"
        return summary, keys, 'key_value'
    except Exception as e:
        return f"解析失败: {e}", [], 'error'

def parse_ppt_summary(filepath):
    try:
        from pptx import Presentation
        prs = Presentation(filepath)
        slide_titles = []
        for i, slide in enumerate(prs.slides[:10]):
            title = ""
            for shape in slide.shapes:
                if hasattr(shape, "text") and shape.text.strip():
                    title = shape.text.strip()[:80]
                    break
            slide_titles.append(f"{i+1}:{title}" if title else f"{i+1}:(无标题)")
        summary = f"幻灯片({len(prs.slides)}张): {'; '.join(slide_titles[:5])}"
        return summary, [f"slide_{i+1}" for i in range(len(prs.slides))], 'slides'
    except Exception as e:
        return f"解析失败: {e}", [], 'error'

def parse_csv_summary(filepath):
    try:
        with open(filepath, 'r', encoding='utf-8') as f:
            first_line = f.readline().strip()
        headers = first_line.split(',')
        summary = f"列头: {', '.join(headers[:15])}"
        return summary, headers, 'tabular'
    except Exception as e:
        return f"解析失败: {e}", [], 'error'

# ─────────────────────────────────────────────
# 核心扫描逻辑
# ─────────────────────────────────────────────
def scan_file(filepath):
    """扫描单个文件，返回完整 entry 结构（含 data_type）"""
    stat = os.stat(filepath)
    ext = os.path.splitext(filepath)[1].lower()
    file_type = SUPPORTED_EXTENSIONS.get(ext, 'unknown')

    drug, product = parse_drug_from_path(filepath)
    batches = extract_batches_from_filename(os.path.basename(filepath))
    data_type = detect_data_type(filepath)  # ← 双层索引核心字段

    summary = ""
    sheets_or_fields = []
    layout_desc = None

    if file_type == 'excel':
        summary, sheets_or_fields, layout_desc = parse_excel_summary(filepath)
        if not batches:
            batches = extract_batches_from_content(filepath)
    elif file_type == 'json':
        summary, sheets_or_fields, layout_desc = parse_json_summary(filepath)
    elif file_type == 'ppt':
        summary, sheets_or_fields, layout_desc = parse_ppt_summary(filepath)
    elif file_type == 'csv':
        summary, sheets_or_fields, layout_desc = parse_csv_summary(filepath)

    rel_path = os.path.relpath(filepath, KB_ROOT)
    study_type = rel_path.split(os.sep)[0] if rel_path else None

    entry = {
        "id": hashlib.md5(filepath.encode()).hexdigest()[:12],
        "data_type": data_type,                          # ← 双层索引核心字段
        "drug": drug,
        "product": product,
        "study_type": study_type,
        "file_path": filepath,
        "relative_path": rel_path,
        "file_type": file_type,
        "file_ext": ext,
        "file_name": os.path.basename(filepath),
        "file_size_kb": round(stat.st_size / 1024, 1),
        "last_modified": datetime.fromtimestamp(stat.st_mtime).strftime('%Y-%m-%dT%H:%M:%S+08:00'),
        "content_hash": compute_hash(filepath),
        "batches": batches,
        "title": os.path.splitext(os.path.basename(filepath))[0],
        "summary": summary,
        "keywords": batches + ([drug] if drug else []) + ([product] if product else []),
        "sheets_or_fields": sheets_or_fields,
    }
    # derived 文件额外标注布局描述
    if data_type == 'derived' and layout_desc:
        entry['layout'] = layout_desc

    return entry

def extract_batches_from_content(filepath):
    batches = []
    try:
        import openpyxl
        wb = openpyxl.load_workbook(filepath, read_only=True, data_only=True)
        for ws in wb.worksheets:
            for row in ws.iter_rows(min_row=1, max_row=min(50, ws.max_row), values_only=True):
                for cell in row:
                    if cell and isinstance(cell, str):
                        found = BATCH_PATTERN.findall(cell)
                        batches.extend([b for b in found if len(b) >= 4])
        wb.close()
    except Exception:
        pass
    return list(set(batches))

def build_batch_index(entries):
    """以批号为枢纽构建索引"""
    batch_index = {}
    for entry in entries:
        if not entry.get('batches'):
            continue
        for batch in entry['batches']:
            if batch not in batch_index:
                batch_index[batch] = {
                    "batch_no": batch,
                    "drug": entry.get('drug'),
                    "product": entry.get('product'),
                    "files": [],          # 每个文件含 data_type
                    "test_items": set(),
                    "dates": [],
                }
            batch_index[batch]['files'].append({
                "file_path": entry['file_path'],
                "file_name": entry['file_name'],
                "data_type": entry.get('data_type', 'unknown'),
                "study_type": entry.get('study_type'),
                "file_type": entry.get('file_type'),
            })
            test_item = infer_test_item(entry['file_name'])
            if test_item:
                batch_index[batch]['test_items'].add(test_item)
            dates = extract_dates_from_file(entry['file_path'])
            batch_index[batch]['dates'].extend(dates)

    for batch in batch_index:
        batch_index[batch]['test_items'] = list(batch_index[batch]['test_items'])
        batch_index[batch]['dates'] = sorted(list(set(batch_index[batch]['dates'])))

    return batch_index

def infer_test_item(filename):
    name = filename.lower()
    if '有关物质' in name or 'related' in name or 'impurity' in name:
        return '有关物质'
    if '含量' in name or 'assay' in name or 'content' in name:
        return '含量'
    if 'pH' in name or 'ph值' in name:
        return 'pH值'
    if '水分' in name or 'water' in name:
        return '水分'
    if '渗透压' in name or 'osmolarity' in name:
        return '渗透压'
    if '稳定性' in name:
        return '稳定性'
    return None

def extract_dates_from_file(filepath):
    dates = []
    date_pattern = re.compile(r'20\d{6}')
    try:
        if filepath.endswith(('.xlsx', '.xlsm')):
            import openpyxl
            wb = openpyxl.load_workbook(filepath, read_only=True, data_only=True)
            for ws in wb.worksheets:
                for row in ws.iter_rows(values_only=True):
                    for cell in row:
                        if cell:
                            found = date_pattern.findall(str(cell))
                            dates.extend(found)
            wb.close()
    except Exception:
        pass
    return dates

# ─────────────────────────────────────────────
# 检测结果提取
# ─────────────────────────────────────────────
def extract_test_results_structured(entries):
    """从 entries 中的 Excel 文件提取结构化检测结果"""
    excel_files = [e['file_path'] for e in entries if e.get('file_type') == 'excel']
    if not excel_files:
        return {}

    try:
        sys.path.insert(0, os.path.dirname(__file__))
        from extractors import build_structured_results
        structured = build_structured_results(excel_files)

        results_file = os.path.join(KB_ROOT, "test_results.json")
        with open(results_file, 'w', encoding='utf-8') as f:
            json.dump(structured, f, ensure_ascii=False, indent=2)
        log(f"检测结果已提取: {results_file}")
        return structured
    except Exception as e:
        log(f"检测结果提取失败: {e}")
        return {}

def enrich_batch_index_with_results(batch_index, structured_results):
    """将结构化检测结果充实到 batch_index"""
    for sub_batch_id, item_map in structured_results.items():
        if not item_map:
            continue
        main_batch = sub_batch_id.split('-')[0] if '-' in sub_batch_id else sub_batch_id
        if main_batch not in batch_index:
            batch_index[main_batch] = {'test_results': {}}
        if 'test_results' not in batch_index[main_batch]:
            batch_index[main_batch]['test_results'] = {}
        batch_index[main_batch]['test_results'][sub_batch_id] = item_map
    return batch_index

# ─────────────────────────────────────────────
# 主扫描流程
# ─────────────────────────────────────────────
def full_scan():
    log("开始全量扫描...")
    entries = []
    processed = 0

    for root, dirs, files in os.walk(KB_ROOT):
        dirs[:] = [d for d in dirs if d not in ['graphify-out', 'jobs', '__pycache__', '.git']]
        for filename in files:
            if filename in EXCLUDED_BASENAMES:
                continue
            ext = os.path.splitext(filename)[1].lower()
            if ext not in SUPPORTED_EXTENSIONS:
                continue
            filepath = os.path.join(root, filename)
            try:
                entry = scan_file(filepath)
                entries.append(entry)
                processed += 1
                if processed % 20 == 0:
                    log(f"已扫描 {processed} 个文件...")
            except Exception as e:
                log(f"扫描失败 {filepath}: {e}")

    # 统计 raw / derived
    raw_n = sum(1 for e in entries if e.get('data_type') == 'raw')
    derived_n = sum(1 for e in entries if e.get('data_type') == 'derived')
    log(f"扫描完成: raw={raw_n}, derived={derived_n}")

    batch_index = build_batch_index(entries)

    log("提取检测结果数值...")
    structured_results = extract_test_results_structured(entries)
    if structured_results:
        batch_index = enrich_batch_index_with_results(batch_index, structured_results)

    index_data = {
        "version": "2.0.0",          # ← 版本升级
        "last_full_scan": datetime.now().strftime('%Y-%m-%dT%H:%M:%S+08:00'),
        "kb_root": KB_ROOT,
        "total_files": len(entries),
        "total_batches": len(batch_index),
        "summary": {
            "raw": raw_n,
            "derived": derived_n,
        },
        "entries": entries,
        "batch_index": batch_index,
    }

    with open(INDEX_FILE, 'w', encoding='utf-8') as f:
        json.dump(index_data, f, ensure_ascii=False, indent=2)

    log(f"全量扫描完成: {len(entries)} 个文件（raw={raw_n}, derived={derived_n}），{len(batch_index)} 个批次")
    trigger_graphify()
    return index_data

def quick_scan(trigger_path=None):
    log("开始增量扫描...")

    if os.path.exists(INDEX_FILE):
        with open(INDEX_FILE, 'r', encoding='utf-8') as f:
            index_data = json.load(f)
        existing_paths = {e['file_path'] for e in index_data.get('entries', [])}
    else:
        index_data = {"entries": [], "batch_index": {}, "summary": {"raw": 0, "derived": 0}}
        existing_paths = set()

    new_entries = []

    def _scan_dir(root_path):
        found = []
        for root, dirs, files in os.walk(root_path):
            dirs[:] = [d for d in dirs if d not in ['graphify-out', 'jobs', '__pycache__', '.git']]
            for filename in files:
                if filename in EXCLUDED_BASENAMES:
                    continue
                ext = os.path.splitext(filename)[1].lower()
                if ext not in SUPPORTED_EXTENSIONS:
                    continue
                filepath = os.path.join(root, filename)
                if filepath in existing_paths:
                    continue
                try:
                    entry = scan_file(filepath)
                    found.append(entry)
                    log(f"  新增 [{entry['data_type']}]: {os.path.relpath(filepath, KB_ROOT)}")
                except Exception as e:
                    log(f"  扫描失败 {filepath}: {e}")
        return found

    if trigger_path:
        if os.path.isfile(trigger_path):
            if trigger_path not in existing_paths:
                entry = scan_file(trigger_path)
                new_entries.append(entry)
                log(f"新增 [{entry['data_type']}]: {trigger_path}")
        elif os.path.isdir(trigger_path):
            new_entries = _scan_dir(trigger_path)
    else:
        new_entries = _scan_dir(KB_ROOT)

    if new_entries:
        raw_n = sum(1 for e in new_entries if e.get('data_type') == 'raw')
        derived_n = sum(1 for e in new_entries if e.get('data_type') == 'derived')
        log(f"增量: 新增 {len(new_entries)} 个文件（raw={raw_n}, derived={derived_n}）")

        index_data['entries'].extend(new_entries)
        index_data['batch_index'] = build_batch_index(index_data['entries'])
        index_data['last_updated'] = datetime.now().strftime('%Y-%m-%dT%H:%M:%S+08:00')
        index_data['total_files'] = len(index_data['entries'])

        # 更新 summary
        index_data['summary'] = {
            "raw": sum(1 for e in index_data['entries'] if e.get('data_type') == 'raw'),
            "derived": sum(1 for e in index_data['entries'] if e.get('data_type') == 'derived'),
        }

        # 重新提取全部检测结果（增量只提新增文件不够，因汇总表可能引用了新的原始数据）
        log("重新提取检测结果数值...")
        all_structured = extract_test_results_structured(index_data['entries'])
        if all_structured:
            index_data['batch_index'] = enrich_batch_index_with_results(
                index_data['batch_index'], all_structured)

        with open(INDEX_FILE, 'w', encoding='utf-8') as f:
            json.dump(index_data, f, ensure_ascii=False, indent=2)

        trigger_graphify()
    else:
        log("无新增文件，索引无需更新")

    return index_data

def trigger_graphify():
    try:
        ensure_dir(JOB_QUEUE_DIR)
        job_file = os.path.join(JOB_QUEUE_DIR, "pending_job.json")
        job_data = {
            "type": "data_lib",
            "index_file": INDEX_FILE,
            "enqueued_at": datetime.now().strftime('%Y-%m-%dT%H:%M:%S+08:00'),
            "kb_root": KB_ROOT,
        }
        with open(job_file, 'w', encoding='utf-8') as f:
            json.dump(job_data, f, ensure_ascii=False)
        log(f"Graphify 作业已入队: {job_file}")
    except Exception as e:
        log(f"Graphify 触发失败: {e}")

# ─────────────────────────────────────────────
# CLI 入口
# ─────────────────────────────────────────────
if __name__ == "__main__":
    import argparse
    parser = argparse.ArgumentParser(description='药品数据信息库扫描器 v2.0.0（双层索引）')
    parser.add_argument('--full', action='store_true', help='全量扫描')
    parser.add_argument('--quick', action='store_true', help='增量扫描')
    parser.add_argument('--path', type=str, help='触发路径（文件或目录）')
    args = parser.parse_args()

    if args.full:
        full_scan()
    elif args.path:
        quick_scan(trigger_path=args.path)
    elif args.quick:
        quick_scan()
    else:
        full_scan()
