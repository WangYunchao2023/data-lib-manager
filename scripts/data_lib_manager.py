#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
药品数据信息库检索工具 (data_lib_manager.py)
版本: 1.0.0
日期: 2026-04-24

功能:
  - 查询药品数据信息库索引
  - 按批号/药物/检测项/文件类型等多维度检索
  - 返回文件路径和摘要信息
"""

import os
import sys
import json
import re
from datetime import datetime

KB_ROOT = "/home/wangyc/Documents/工作/0 库/药品数据信息库"
INDEX_FILE = os.path.join(KB_ROOT, "data_index.json")

# ─────────────────────────────────────────────
# 工具函数
# ─────────────────────────────────────────────
def load_index():
    if not os.path.exists(INDEX_FILE):
        print(f"索引文件不存在: {INDEX_FILE}")
        print("请先运行: python3 data_lib_scanner.py --full")
        sys.exit(1)
    with open(INDEX_FILE, 'r', encoding='utf-8') as f:
        return json.load(f)

def highlight(text, keywords):
    """高亮关键词"""
    for kw in keywords:
        text = text.replace(kw, f"\033[1;33m{kw}\033[0m")
    return text

# ─────────────────────────────────────────────
# 检索函数
# ─────────────────────────────────────────────
def query_index(data, keyword=None, batch=None, drug=None, study_type=None,
                test_item=None, file_type=None, list_batches=False,
                list_all=False, format='table'):
    """多维度检索"""
    entries = data.get('entries', [])
    batch_index = data.get('batch_index', {})

    # 批号优先查询
    if batch:
        if batch in batch_index:
            info = batch_index[batch]
            print(f"\n{'='*60}")
            print(f"批号: {batch}")
            print(f"药物: {info.get('drug', '未知')}")
            print(f"产品: {info.get('product', '未知')}")
            print(f"{'='*60}")

            files = info.get('files', [])
            print(f"\n关联文件 ({len(files)} 个):")
            for f in files:
                print(f"  • {f['file_name']}")
                print(f"    路径: {f['file_path']}")
                print(f"    类型: {f.get('study_type', 'N/A')} | {f.get('file_type', 'N/A')}")

            test_items = info.get('test_items', [])
            if test_items:
                print(f"\n检测项目（推断）: {', '.join(test_items)}")

            dates = info.get('dates', [])
            if dates:
                print(f"涉及日期: {', '.join(dates[:10])}")

            # 显示提取的结构化检测结果
            # 结构: {sub_batch_id: {item_name: [result_entries]}}
            test_results = info.get('test_results', {})
            if test_results:
                print(f"\n{'='*60}")
                print(f"检测结果（已提取数值）:")
                main_batch = batch  # e.g. 'LMS002'
                # 按子批次号排序
                for sub_batch_id, item_map in sorted(test_results.items()):
                    if not item_map:
                        continue
                    # 跳过主批次自身键（来自原始数据文件，无子批次信息）
                    if sub_batch_id == main_batch:
                        continue
                    print(f"\n  子批 {sub_batch_id}:")
                    # 按检测项排序
                    for item_name, entries in sorted(item_map.items()):
                        if not entries:
                            continue
                        entries_sorted = sorted(entries, key=lambda x: (x.get('test_date') or '', x.get('conditions') or ''))
                        print(f"    【{item_name}】")
                        for r in entries_sorted:
                            date = r.get('test_date', 'N/A')
                            cond = r.get('conditions', '')
                            rerun = ' [复检]' if r.get('is_rerun') else ''
                            val = r.get('report_value') or r.get('value', '?')
                            unit = r.get('unit', '%')
                            cond_str = f" [{cond}]" if cond else ''
                            print(f"      {date}{cond_str}{rerun}: {val}{unit}")
            print()
        else:
            print(f"未找到批号: {batch}")
        return

    # 列出所有批次
    if list_batches:
        batches = batch_index
        if drug:
            batches = {k: v for k, v in batches.items() if v.get('drug') and drug.lower() in v.get('drug', '').lower()}
        print(f"\n{'='*60}")
        print(f"批次列表 (共 {len(batches)} 个)")
        print(f"{'='*60}")
        for batch_no, info in sorted(batches.items()):
            drug = info.get('drug', '未知')
            product = info.get('product', '')
            test_items = ', '.join(info.get('test_items', [])[:3])
            n_files = len(info.get('files', []))
            print(f"  {batch_no} | {drug}{' - '+product if product else ''}")
            if test_items:
                print(f"         检测项: {test_items}")
            print(f"         文件数: {n_files} 个")
        print()
        return

    # 列出所有条目
    if list_all:
        print(f"\n{'='*60}")
        print(f"全部文件 ({len(entries)} 个)")
        print(f"{'='*60}")
        for e in entries:
            batches_str = f" [批号: {', '.join(e.get('batches', []))}]" if e.get('batches') else ""
            drug_str = f" | {e.get('drug', '')}" if e.get('drug') else ""
            print(f"  {e['file_name']}{batches_str}{drug_str}")
            print(f"    路径: {e.get('relative_path', e['file_path'])}")
            if e.get('summary') and e['summary'] not in ['解析失败']:
                print(f"    摘要: {e['summary'][:100]}")
        print()
        return

    # 关键词检索
    if keyword:
        keyword_lower = keyword.lower()
        results = []
        for e in entries:
            # 匹配文件名、摘要、批号、药物名、关键词
            searchable = ' '.join([
                e.get('file_name', ''),
                e.get('title', ''),
                e.get('summary', ''),
                ' '.join(e.get('batches', [])),
                e.get('drug') or '',
                e.get('product') or '',
            ]).lower()
            if keyword_lower in searchable:
                results.append(e)

        if not results:
            print(f"未找到包含 '{keyword}' 的文件")
            return

        print(f"\n关键词 '{keyword}' 检索结果 ({len(results)} 个):")
        print(f"{'='*60}")
        for e in results:
            batches_str = f" [批号: {', '.join(e.get('batches', []))}]" if e.get('batches') else ""
            drug_str = f" | {e.get('drug', '')}" if e.get('drug') else ""
            print(f"  {e['file_name']}{batches_str}{drug_str}")
            print(f"    路径: {e.get('relative_path', '')}")
            if e.get('summary') and e['summary'] not in ['解析失败']:
                print(f"    摘要: {e['summary'][:120]}")
            if e.get('sheets_or_fields'):
                print(f"    内容: {', '.join(e['sheets_or_fields'][:8])}")
        print()
        return

    # 条件组合检索
    if drug or study_type or test_item or file_type:
        results = []
        for e in entries:
            if drug and e.get('drug') and drug.lower() not in e.get('drug', '').lower():
                continue
            if study_type and e.get('study_type') != study_type:
                continue
            if test_item and not any(test_item.lower() in fn.lower() for fn in [e.get('file_name',''), e.get('title','')]):
                continue
            if file_type and e.get('file_type') != file_type:
                continue
            results.append(e)

        print(f"\n筛选条件检索结果 ({len(results)} 个):")
        if drug: print(f"  药物: {drug}")
        if study_type: print(f"  研究类型: {study_type}")
        if test_item: print(f"  检测项: {test_item}")
        if file_type: print(f"  文件类型: {file_type}")
        print(f"{'='*60}")
        for e in results:
            batches_str = f" [批号: {', '.join(e.get('batches', []))}]" if e.get('batches') else ""
            print(f"  • {e['file_name']}{batches_str}")
            print(f"    {e.get('relative_path', e['file_path'])}")
        print()
        return

    # 默认：显示统计
    print_stat(data)

def print_stat(data):
    """打印统计信息"""
    entries = data.get('entries', [])
    batch_index = data.get('batch_index', {})

    file_types = {}
    study_types = {}
    for e in entries:
        ft = e.get('file_type', 'unknown')
        file_types[ft] = file_types.get(ft, 0) + 1
        st = e.get('study_type', 'unknown')
        study_types[st] = study_types.get(st, 0) + 1

    print(f"""
{'='*60}
药品数据信息库 - 统计概览
{'='*60}
  根目录: {data.get('kb_root', KB_ROOT)}
  总文件: {len(entries)} 个
  总批次: {len(batch_index)} 个
  索引版本: {data.get('version', 'N/A')}
  最后扫描: {data.get('last_full_scan', data.get('last_updated', 'N/A'))}

文件类型分布:
{chr(10).join(f"    {k}: {v} 个" for k, v in sorted(file_types.items()))}

研究类型分布:
{chr(10).join(f"    {k}: {v} 个" for k, v in sorted(study_types.items()))}
""")

# ─────────────────────────────────────────────
# CLI 入口
# ─────────────────────────────────────────────
if __name__ == "__main__":
    import argparse
    parser = argparse.ArgumentParser(description='药品数据信息库检索工具')
    parser.add_argument('--query', type=str, help='关键词检索')
    parser.add_argument('--batch', type=str, help='按批号查询')
    parser.add_argument('--drug', type=str, help='按药物名筛选')
    parser.add_argument('--type', '--study-type', dest='study_type', type=str, help='按研究类型筛选 (跟检数据/非临床研究/申报沟通/样品制备信息)')
    parser.add_argument('--test-item', type=str, help='按检测项目筛选')
    parser.add_argument('--file-type', type=str, help='按文件类型筛选 (excel/json/ppt/pdf)')
    parser.add_argument('--list-batches', action='store_true', help='列出所有批次')
    parser.add_argument('--list-all', action='store_true', help='列出所有文件')
    parser.add_argument('--stat', action='store_true', help='显示统计信息')
    parser.add_argument('--format', type=str, default='table', help='输出格式')
    args = parser.parse_args()

    data = load_index()

    if args.stat:
        print_stat(data)
    else:
        query_index(
            data,
            keyword=args.query,
            batch=args.batch,
            drug=args.drug,
            study_type=args.study_type,
            test_item=args.test_item,
            file_type=args.file_type,
            list_batches=args.list_batches,
            list_all=args.list_all,
            format=args.format,
        )