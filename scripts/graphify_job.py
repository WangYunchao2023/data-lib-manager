#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Graphify 作业队列管理 (graphify_job.py)
版本: 1.0.0
日期: 2026-04-24

功能:
  - 管理 graphify 图谱构建作业队列
  - 支持 enqueue/dequeue/run-now 等操作
  - 复用 knowledge-base-manager 的 graphify 流程
"""

import os
import sys
import json
import subprocess
import time
from datetime import datetime

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
JOB_QUEUE_DIR = os.path.join(os.path.dirname(SCRIPT_DIR), "jobs")
LOCK_FILE = os.path.join(JOB_QUEUE_DIR, "graphify.lock")

def log(msg):
    print(f"[{datetime.now().strftime('%H:%M:%S')}] {msg}", flush=True)

def ensure_dir(path):
    os.makedirs(path, exist_ok=True)

# ─────────────────────────────────────────────
# 作业队列操作
# ─────────────────────────────────────────────
def enqueue(index_file=None, kb_root=None):
    """加入作业队列"""
    ensure_dir(JOB_QUEUE_DIR)
    job_file = os.path.join(JOB_QUEUE_DIR, "pending_job.json")
    job_data = {
        "type": "data_lib",
        "index_file": index_file or "/home/wangyc/Documents/工作/0 库/药品数据信息库/data_index.json",
        "kb_root": kb_root or "/home/wangyc/Documents/工作/0 库/药品数据信息库",
        "enqueued_at": datetime.now().strftime('%Y-%m-%dT%H:%M:%S+08:00'),
    }
    with open(job_file, 'w', encoding='utf-8') as f:
        json.dump(job_data, f, ensure_ascii=False)
    log(f"作业已入队: {job_file}")
    return True

def dequeue():
    """取出作业执行"""
    job_file = os.path.join(JOB_QUEUE_DIR, "pending_job.json")
    lock_file = LOCK_FILE

    # 检查锁
    if os.path.exists(lock_file):
        lock_time = os.path.getmtime(lock_file)
        if time.time() - lock_time < 600:  # 10分钟内
            log("图谱构建进行中，跳过")
            return False
        else:
            os.remove(lock_file)

    if not os.path.exists(job_file):
        log("队列为空")
        return False

    with open(job_file, 'r', encoding='utf-8') as f:
        job_data = json.load(f)

    # 创建锁
    with open(lock_file, 'w') as f:
        f.write(str(time.time()))

    log(f"开始构建图谱: {job_data.get('kb_root')}")
    run_graphify(job_data)
    
    # 删除作业文件，释放锁
    os.remove(job_file)
    if os.path.exists(lock_file):
        os.remove(lock_file)
    
    log("图谱构建完成")
    return True

def run_graphify(job_data):
    """执行 graphify 图谱构建"""
    index_file = job_data.get('index_file')
    kb_root = job_data.get('kb_root')
    graphify_out = os.path.join(kb_root, "graphify-out")

    try:
        import graphify
        
        # 读取索引文件
        with open(index_file, 'r', encoding='utf-8') as f:
            index_data = json.load(f)
        
        entries = index_data.get('entries', [])
        batch_index = index_data.get('batch_index', {})

        # 构建节点和边
        nodes = []
        edges = []

        # 药物/产品节点
        drug_nodes = {}
        for entry in entries:
            drug = entry.get('drug')
            product = entry.get('product')
            if drug:
                node_id = f"drug:{drug}"
                if node_id not in drug_nodes:
                    drug_nodes[node_id] = {"id": node_id, "type": "drug", "label": drug}
                    nodes.append(drug_nodes[node_id])
        
        # 批号节点
        for batch_no, batch_info in batch_index.items():
            batch_node = {
                "id": f"batch:{batch_no}",
                "type": "batch",
                "label": batch_no,
                "drug": batch_info.get('drug'),
                "product": batch_info.get('product'),
                "test_items": batch_info.get('test_items', []),
            }
            nodes.append(batch_node)

            # 批号 → 药物 边
            drug = batch_info.get('drug')
            if drug and f"drug:{drug}" in drug_nodes:
                edges.append({"from": f"batch:{batch_no}", "to": f"drug:{drug}", "type": "belongs_to"})

            # 批号 → 文件 边
            for f in batch_info.get('files', []):
                file_node_id = f"file:{f['file_path']}"
                nodes.append({"id": file_node_id, "type": "file", "label": f['file_name']})
                edges.append({"from": f"batch:{batch_no}", "to": file_node_id, "type": "has_file"})

        # 文件 → 研究类型 边
        study_type_nodes = {}
        for entry in entries:
            study_type = entry.get('study_type')
            if study_type and study_type not in study_type_nodes:
                study_type_nodes[study_type] = {"id": f"study:{study_type}", "type": "study_type", "label": study_type}
                nodes.append(study_type_nodes[study_type])
            
            file_node_id = f"file:{entry['file_path']}"
            if study_type and study_type in study_type_nodes:
                edges.append({"from": file_node_id, "to": f"study:{study_type}", "type": "belongs_to"})

        # 输出
        ensure_dir(graphify_out)
        graph_data = {
            "version": "1.0",
            "generated_at": datetime.now().strftime('%Y-%m-%dT%H:%M:%S+08:00'),
            "total_nodes": len(nodes),
            "total_edges": len(edges),
            "nodes": nodes,
            "edges": edges,
        }

        with open(os.path.join(graphify_out, "graph.json"), 'w', encoding='utf-8') as f:
            json.dump(graph_data, f, ensure_ascii=False, indent=2)

        log(f"图谱已生成: {len(nodes)} 节点, {len(edges)} 边")
        return True

    except ImportError:
        log("graphify 模块未安装，跳过图谱构建")
        return False
    except Exception as e:
        log(f"图谱构建失败: {e}")
        return False

def status():
    """查看队列状态"""
    job_file = os.path.join(JOB_QUEUE_DIR, "pending_job.json")
    lock_file = LOCK_FILE

    print("Graphify 作业队列状态")
    print("=" * 40)

    if os.path.exists(job_file):
        with open(job_file, 'r', encoding='utf-8') as f:
            job_data = json.load(f)
        print(f"待处理作业: {job_data.get('type')}")
        print(f"入队时间: {job_data.get('enqueued_at')}")
        print(f"索引文件: {job_data.get('index_file')}")
    else:
        print("队列为空，无待处理作业")

    if os.path.exists(lock_file):
        lock_time = os.path.getmtime(lock_file)
        age = time.time() - lock_time
        print(f"\n构建锁: 进行中 ({age:.0f}秒前)")

    graph_json = "/home/wangyc/Documents/工作/0 库/药品数据信息库/graphify-out/graph.json"
    if os.path.exists(graph_json):
        with open(graph_json, 'r', encoding='utf-8') as f:
            g = json.load(f)
        print(f"\n已生成的图谱:")
        print(f"  节点数: {g.get('total_nodes', 0)}")
        print(f"  边数: {g.get('total_edges', 0)}")
        print(f"  生成时间: {g.get('generated_at', 'N/A')}")
    else:
        print("\n图谱未生成")

# ─────────────────────────────────────────────
# CLI 入口
# ─────────────────────────────────────────────
if __name__ == "__main__":
    import argparse
    parser = argparse.ArgumentParser(description='Graphify 作业队列管理')
    parser.add_argument('--enqueue', action='store_true', help='加入作业队列')
    parser.add_argument('--dequeue', action='store_true', help='取出作业执行')
    parser.add_argument('--run-now', action='store_true', help='立即执行（强制）')
    parser.add_argument('--status', action='store_true', help='查看队列状态')
    args = parser.parse_args()

    if args.status:
        status()
    elif args.run_now:
        job_data = {
            "type": "data_lib",
            "index_file": "/home/wangyc/Documents/工作/0 库/药品数据信息库/data_index.json",
            "kb_root": "/home/wangyc/Documents/工作/0 库/药品数据信息库",
        }
        run_graphify(job_data)
    elif args.dequeue:
        dequeue()
    elif args.enqueue:
        enqueue()
    else:
        status()