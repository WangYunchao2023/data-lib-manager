#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
药品数据信息库扫描器 (data_lib_scanner.py)
版本: 1.0.0
日期: 2026-04-24

功能:
  - 全量/增量扫描药品数据信息库
  - 按文件类型调用对应解析器提取元数据
  - 构建以批号为枢纽的全局索引
  - 生成 graphify 图谱作业
"""

import os
import sys
import json
import hashlib
import re
import subprocess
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
# 排除：以20开头的8位日期、纯年份如2026
BATCH_PATTERN = re.compile(r'(?<!\d)([A-Z]{2,}\d{3,}|[A-Z]+\d{2,}|[a-zA-Z]{2,}\d{3,}|LOT[_\-]?\d+|批号[_\s]?\w+)(?!\d)', re.IGNORECASE)

SUPPORTED_EXTENSIONS = {
    '.xlsx': 'excel',
    '.xlsm': 'excel',
    '.xls': 'excel',
    '.pdf': 'pdf',
    '.docx': 'docx',
    '.doc': 'docx',
    '.pptx': 'ppt',
    '.ppt': 'ppt',
    '.json': 'json',
    '.csv': 'csv',
    '.txt': 'text',
    '.md': 'markdown',
}

# 扫描时排除的文件（索引自身产物，不应被索引）
EXCLUDED_BASENAMES = {'data_index.json', 'test_results.json', 'guidance_index.json'}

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
    """从文件名提取批号"""
    name = os.path.splitext(os.path.basename(filename))[0]
    matches = BATCH_PATTERN.findall(name)
    # 去重 + 过滤太短的
    return list(set([m for m in matches if len(m) >= 4]))

def parse_drug_from_path(filepath):
    """从路径解析药物名和产品名"""
    rel = os.path.relpath(filepath, KB_ROOT)
    parts = rel.split(os.sep)
    drug, product = None, None
    if len(parts) >= 2:
        if parts[0] == '跟检数据' and len(parts) >= 2:
            drug_product = parts[1]
            if '-' in drug_product:
                drug, product = drug_product.split('-', 1)
            else:
                drug = drug_product
        elif parts[0] == '申报沟通' and len(parts) >= 2:
            drug = parts[1]
    return drug, product

# ─────────────────────────────────────────────
# 文件类型解析器
# ─────────────────────────────────────────────
def parse_excel_summary(filepath):
    """解析 Excel/xlsm，返回工作表结构和摘要"""
    try:
        import openpyxl
        wb = openpyxl.load_workbook(filepath, read_only=True, data_only=True)
        sheets = wb.sheetnames
        summary = f"工作表: {', '.join(sheets)}"
        # 尝试读第一行作为列头
        headers = []
        for ws_name in sheets[:2]:
            ws = wb[ws_name]
            try:
                row = next(ws.iter_rows(min_row=1, max_row=1, values_only=True))
                headers = [str(c) if c else '' for c in row if c]
                if headers:
                    break
            except StopIteration:
                pass
        if headers:
            summary += f" | 列头: {', '.join(headers[:10])}"
        wb.close()
        return summary, sheets
    except Exception as e:
        return f"解析失败: {e}", []

def parse_json_summary(filepath):
    """解析 JSON，返回结构和摘要"""
    try:
        with open(filepath, 'r', encoding='utf-8') as f:
            data = json.load(f)
        keys = list(data.keys()) if isinstance(data, dict) else []
        summary = f"字段: {', '.join(keys[:15])}"
        if 'cro_list' in data:
            summary += f" | CRO数量: {len(data.get('cro_list', {}))}"
        return summary, keys
    except Exception as e:
        return f"解析失败: {e}", []

def parse_ppt_summary(filepath):
    """解析 PPT，提取幻灯片标题"""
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
        return summary, [f"slide_{i+1}" for i in range(len(prs.slides))]
    except Exception as e:
        return f"解析失败: {e}", []

def parse_csv_summary(filepath):
    """解析 CSV，返回列头"""
    try:
        with open(filepath, 'r', encoding='utf-8') as f:
            first_line = f.readline().strip()
        headers = first_line.split(',')
        summary = f"列头: {', '.join(headers[:15])}"
        return summary, headers
    except Exception as e:
        return f"解析失败: {e}", []

# ─────────────────────────────────────────────
# 核心扫描逻辑
# ─────────────────────────────────────────────
def scan_file(filepath):
    """扫描单个文件，返回 entry 结构"""
    stat = os.stat(filepath)
    ext = os.path.splitext(filepath)[1].lower()
    file_type = SUPPORTED_EXTENSIONS.get(ext, 'unknown')

    drug, product = parse_drug_from_path(filepath)
    batches = extract_batches_from_filename(os.path.basename(filepath))

    summary = ""
    sheets_or_fields = []
    if file_type == 'excel':
        summary, sheets_or_fields = parse_excel_summary(filepath)
        # 从 Excel 内容扫描批号
        if not batches:
            batches = extract_batches_from_content(filepath)
    elif file_type == 'json':
        summary, sheets_or_fields = parse_json_summary(filepath)
    elif file_type == 'ppt':
        summary, sheets_or_fields = parse_ppt_summary(filepath)
    elif file_type == 'csv':
        summary, sheets_or_fields = parse_csv_summary(filepath)

    rel_path = os.path.relpath(filepath, KB_ROOT)
    entry = {
        "id": hashlib.md5(filepath.encode()).hexdigest()[:12],
        "drug": drug,
        "product": product,
        "study_type": rel_path.split(os.sep)[0] if rel_path else None,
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
    return entry

def extract_batches_from_content(filepath):
    """从 Excel/CSV 内容中提取批号"""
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
                    "files": [],
                    "test_items": set(),
                    "dates": [],
                }
            batch_index[batch]['files'].append({
                "file_path": entry['file_path'],
                "file_name": entry['file_name'],
                "study_type": entry.get('study_type'),
                "file_type": entry.get('file_type'),
            })
            # 从文件名推断检测项
            test_item = infer_test_item(entry['file_name'])
            if test_item:
                batch_index[batch]['test_items'].add(test_item)
            # 尝试从Excel列头或内容获取时间
            dates = extract_dates_from_file(entry['file_path'])
            batch_index[batch]['dates'].extend(dates)

    # 转换 set 为 list
    for batch in batch_index:
        batch_index[batch]['test_items'] = list(batch_index[batch]['test_items'])
        batch_index[batch]['dates'] = sorted(list(set(batch_index[batch]['dates'])))

    return batch_index

def infer_test_item(filename):
    """从文件名推断检测项目"""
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
    """从 Excel 中提取日期"""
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
# 主扫描流程
# ─────────────────────────────────────────────

def extract_test_results_structured(entries):
    """从 entries 中的 Excel 文件提取结构化检测结果，
    返回: {batch_id: {test_item: [result_entries]}}
    同时生成 test_results.json 到 KB_ROOT
    """
    excel_files = [e['file_path'] for e in entries if e.get('file_type') == 'excel']
    if not excel_files:
        return {}

    try:
        # 复用 extract_test_results.py 的核心函数
        sys.path.insert(0, os.path.dirname(__file__))
        from extract_test_results import build_structured_results
        structured = build_structured_results(excel_files)

        # 同时保存一份结构化 JSON
        results_file = os.path.join(KB_ROOT, "test_results.json")
        with open(results_file, 'w', encoding='utf-8') as f:
            json.dump(structured, f, ensure_ascii=False, indent=2)
        log(f"检测结果已提取: {results_file}")
        return structured
    except Exception as e:
        log(f"检测结果提取失败: {e}")
        return {}


def enrich_batch_index_with_results(batch_index, structured_results):
    """"将结构化检测结果充实到 batch_index 的每个批次中
    结构: batch_index[main_batch]['test_results']['LMS002-260401-05'] = {item: [entries]}
    即按子批次号组织，同一主批次下的所有子批次检测结果都汇聚在一起
    """
    for sub_batch_id, item_map in structured_results.items():
        if not item_map:
            continue
        # sub_batch_id 形如 LMS002-260401-05
        # 提取主批次号
        main_batch = sub_batch_id.split('-')[0] if '-' in sub_batch_id else sub_batch_id

        if main_batch not in batch_index:
            # 未知批次，建立新条目
            batch_index[main_batch] = {'test_results': {}}
        if 'test_results' not in batch_index[main_batch]:
            batch_index[main_batch]['test_results'] = {}
        # 每个子批次号独立键
        batch_index[main_batch]['test_results'][sub_batch_id] = item_map
    return batch_index


def full_scan():
    """全量扫描"""
    log("开始全量扫描...")
    entries = []
    processed = 0

    for root, dirs, files in os.walk(KB_ROOT):
        # 跳过 graphify-out 和 jobs 目录
        dirs[:] = [d for d in dirs if d not in ['graphify-out', 'jobs', '__pycache__']]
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

    batch_index = build_batch_index(entries)

    # 提取结构化检测结果
    log("提取检测结果数值...")
    structured_results = extract_test_results_structured(entries)
    if structured_results:
        batch_index = enrich_batch_index_with_results(batch_index, structured_results)

    index_data = {
        "version": "1.0.0",
        "last_full_scan": datetime.now().strftime('%Y-%m-%dT%H:%M:%S+08:00'),
        "kb_root": KB_ROOT,
        "total_files": len(entries),
        "total_batches": len(batch_index),
        "entries": entries,
        "batch_index": batch_index,
    }

    with open(INDEX_FILE, 'w', encoding='utf-8') as f:
        json.dump(index_data, f, ensure_ascii=False, indent=2)

    log(f"全量扫描完成: {len(entries)} 个文件, {len(batch_index)} 个批次")
    return index_data

def quick_scan(trigger_path=None):
    """增量扫描：只检查新增/变化的文件"""
    log("开始增量扫描...")

    if os.path.exists(INDEX_FILE):
        with open(INDEX_FILE, 'r', encoding='utf-8') as f:
            index_data = json.load(f)
        existing_hashes = {e['content_hash'] for e in index_data.get('entries', [])}
        existing_paths = {e['file_path'] for e in index_data.get('entries', [])}
    else:
        index_data = {"entries": [], "batch_index": {}}
        existing_hashes, existing_paths = set(), set()

    new_entries = []
    updated = 0

    if trigger_path:
        # 只扫描触发路径
        if os.path.isfile(trigger_path):
            if trigger_path not in existing_paths:
                try:
                    entry = scan_file(trigger_path)
                    new_entries.append(entry)
                    log(f"新增文件: {trigger_path}")
                except Exception as e:
                    log(f"扫描失败 {trigger_path}: {e}")
        elif os.path.isdir(trigger_path):
            for root, dirs, files in os.walk(trigger_path):
                dirs[:] = [d for d in dirs if d not in ['graphify-out', 'jobs', '__pycache__']]
                for filename in files:
                    filepath = os.path.join(root, filename)
                    if filepath in existing_paths:
                        continue
                    ext = os.path.splitext(filename)[1].lower()
                    if ext in SUPPORTED_EXTENSIONS:
                        try:
                            entry = scan_file(filepath)
                            new_entries.append(entry)
                        except Exception as e:
                            log(f"扫描失败 {filepath}: {e}")
    else:
        # 扫描全部
        for root, dirs, files in os.walk(KB_ROOT):
            dirs[:] = [d for d in dirs if d not in ['graphify-out', 'jobs', '__pycache__']]
            for filename in files:
                ext = os.path.splitext(filename)[1].lower()
                if ext not in SUPPORTED_EXTENSIONS:
                    continue
                filepath = os.path.join(root, filename)
                if filepath in existing_paths:
                    continue
                try:
                    entry = scan_file(filepath)
                    new_entries.append(entry)
                    updated += 1
                except Exception as e:
                    log(f"扫描失败 {filepath}: {e}")

    if new_entries:
        index_data['entries'].extend(new_entries)
        index_data['batch_index'] = build_batch_index(index_data['entries'])
        index_data['last_updated'] = datetime.now().strftime('%Y-%m-%dT%H:%M:%S+08:00')
        index_data['total_files'] = len(index_data['entries'])
        index_data['total_batches'] = len(index_data['batch_index'])

        # 增量提取新 Excel 文件的检测结果
        new_excel = [e for e in new_entries if e.get('file_type') == 'excel']
        if new_excel:
            log(f"提取新增检测结果 ({len(new_excel)} 个Excel)...")
            new_files = [e['file_path'] for e in new_excel]
            try:
                sys.path.insert(0, os.path.dirname(__file__))
                from extract_test_results import build_structured_results
                structured = build_structured_results(new_files)
                if structured:
                    index_data['batch_index'] = enrich_batch_index_with_results(
                        index_data['batch_index'], structured)
                results_file = os.path.join(KB_ROOT, "test_results.json")
                with open(results_file, 'w', encoding='utf-8') as f:
                    all_structured = structured
                    # 合并已有的 test_results
                    existing = {}
                    for batch_id, batch_info in index_data['batch_index'].items():
                        if 'test_results' in batch_info:
                            existing[batch_id] = batch_info['test_results']
                    all_structured = existing
                    # 重新从全部 entries 构建完整结果
                    all_structured = build_structured_results(
                        [e['file_path'] for e in index_data['entries'] if e.get('file_type') == 'excel']
                    )
                    with open(results_file, 'w', encoding='utf-8') as rf:
                        json.dump(all_structured, rf, ensure_ascii=False, indent=2)
            except Exception as e:
                log(f"检测结果提取失败: {e}")

        with open(INDEX_FILE, 'w', encoding='utf-8') as f:
            json.dump(index_data, f, ensure_ascii=False, indent=2)

        log(f"增量扫描完成: 新增 {len(new_entries)} 个文件")

        # 触发 graphify 图谱更新
        trigger_graphify()
    else:
        log("无新增文件，索引无需更新")

    return index_data

def trigger_graphify():
    """触发 graphify 图谱更新"""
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
    parser = argparse.ArgumentParser(description='药品数据信息库扫描器')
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