#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
触发扫描脚本 (trigger_scan.py)
版本: 1.0.0
日期: 2026-04-24

功能:
  - 被其它 Agent/Skill 在写入文件后调用
  - 自动检测文件类型，触发增量扫描
  - 自动触发 graphify 图谱更新

使用方式:
  python3 trigger_scan.py --path /path/to/new_file.xlsx
  python3 trigger_scan.py --dir /path/to/new_folder/
  python3 trigger_scan.py --path /path/to/file.xlsx --watch  # 带监控
"""

import os
import sys
import json
import time
import subprocess
from pathlib import Path

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
SCANNER_SCRIPT = os.path.join(SCRIPT_DIR, "data_lib_scanner.py")
GRAPHIFY_JOB_SCRIPT = os.path.join(SCRIPT_DIR, "graphify_job.py")
DATA_INDEX_FILE = "/home/wangyc/Documents/工作/0 库/药品数据信息库/data_index.json"
JOB_QUEUE_DIR = os.path.join(os.path.dirname(SCRIPT_DIR), "jobs")

def log(msg):
    print(f"[{time.strftime('%H:%M:%S')}] {msg}", flush=True)

def ensure_dir(path):
    os.makedirs(path, exist_ok=True)

def trigger_scan(trigger_path=None):
    """触发增量扫描"""
    cmd = ["python3", SCANNER_SCRIPT, "--quick"]
    if trigger_path:
        cmd.extend(["--path", trigger_path])
    
    log(f"执行扫描: {' '.join(cmd)}")
    result = subprocess.run(cmd, capture_output=True, text=True)
    if result.stdout:
        print(result.stdout)
    if result.stderr:
        print(result.stderr, file=sys.stderr)
    return result.returncode == 0

def enqueue_graphify():
    """将 graphify 作业加入队列"""
    ensure_dir(JOB_QUEUE_DIR)
    job_file = os.path.join(JOB_QUEUE_DIR, "pending_job.json")
    job_data = {
        "type": "data_lib",
        "index_file": DATA_INDEX_FILE,
        "enqueued_at": time.strftime('%Y-%m-%dT%H:%M:%S+08:00'),
    }
    with open(job_file, 'w', encoding='utf-8') as f:
        json.dump(job_data, f, ensure_ascii=False)
    log(f"Graphify 作业已入队")

if __name__ == "__main__":
    import argparse
    parser = argparse.ArgumentParser(description='触发药品数据信息库扫描')
    parser.add_argument('--path', type=str, help='触发路径（文件或目录）')
    parser.add_argument('--dir', type=str, help='触发目录')
    parser.add_argument('--no-graphify', action='store_true', help='跳过 graphify 触发')
    args = parser.parse_args()

    trigger_path = args.path or args.dir

    # 执行扫描
    success = trigger_scan(trigger_path)

    # 触发 graphify 更新
    if success and not args.no_graphify:
        enqueue_graphify()

    if success:
        log("触发完成")
        sys.exit(0)
    else:
        log("触发失败")
        sys.exit(1)