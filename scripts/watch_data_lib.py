#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
药品数据信息库 watchdog 监控脚本
版本: 1.0.0
日期: 2026-04-24

功能:
  - 监控药品数据信息库目录（递归）
  - 检测到文件新增/修改/删除时，自动触发增量扫描 + graphify 图谱更新
  - 支持目录新增（对新目录也启动监控）

使用方式:
  python3 watch_data_lib.py              # 前台运行
  python3 watch_data_lib.py --daemon    # 后台运行（systemd）
"""

import os
import sys
import time
import json
import argparse
import logging
from pathlib import Path
from datetime import datetime

try:
    from watchdog.observers import Observer
    from watchdog.events import FileSystemEventHandler, FileSystemEvent
except ImportError:
    print("请安装 watchdog: pip install watchdog")
    sys.exit(1)

# ─────────────────────────────────────────────
# 配置
# ─────────────────────────────────────────────
KB_ROOT = "/home/wangyc/Documents/工作/0 库/药品数据信息库"
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
SCANNER_SCRIPT = os.path.join(SCRIPT_DIR, "data_lib_scanner.py")
TRIGGER_SCRIPT = os.path.join(SCRIPT_DIR, "trigger_scan.py")
LOG_FILE = "/tmp/watch_data_lib.log"

SUPPORTED_EXTENSIONS = {
    '.xlsx', '.xlsm', '.xls', '.pdf', '.docx', '.doc',
    '.pptx', '.ppt', '.json', '.csv', '.txt', '.md',
    '.pptm', '.docm', '.zip', '.rar',
}

# 排除目录
EXCLUDE_DIRS = {'graphify-out', 'jobs', '__pycache__', '.git', '.tmp'}

# ─────────────────────────────────────────────
# 日志
# ─────────────────────────────────────────────
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s [%(levelname)s] %(message)s',
    handlers=[
        logging.FileHandler(LOG_FILE),
        logging.StreamHandler(sys.stdout),
    ],
)
log = logging.getLogger(__name__)

# ─────────────────────────────────────────────
# 事件处理器
# ─────────────────────────────────────────────
class DataLibEventHandler(FileSystemEventHandler):
    """监控事件处理器"""

    def __init__(self, scanner_script, trigger_script):
        self.scanner_script = scanner_script
        self.trigger_script = trigger_script
        self.pending_paths = {}  # path -> first seen time
        self.cooldown = 2.0  # 秒内合并同一文件的多次事件
        self.processing_interval = 5.0  # 处理间隔
        self.last_process = 0
        self._dirty = False

    def should_process(self, path):
        """判断是否应该处理该路径"""
        if not os.path.exists(path):
            return False
        # 检查是否在排除目录
        parts = path.split(os.sep)
        for ex in EXCLUDE_DIRS:
            if ex in parts:
                return False
        # 检查扩展名
        ext = os.path.splitext(path)[1].lower()
        return ext in SUPPORTED_EXTENSIONS or os.path.isdir(path)

    def on_any_event(self, event: FileSystemEvent):
        """任何文件事件都触发检查"""
        if event.is_directory:
            return
        self._dirty = True

    def get_pending_trigger(self):
        """获取待触发路径（合并后）"""
        if not self._dirty:
            return None
        if time.time() - self.last_process < self.processing_interval:
            return None
        self._dirty = False
        self.last_process = time.time()
        return KB_ROOT  # 整库增量扫描

    def trigger_scan(self, trigger_path=None):
        """触发增量扫描"""
        import subprocess
        cmd = ["python3", self.scanner_script, "--quick"]
        if trigger_path:
            cmd.extend(["--path", trigger_path])
        log.info(f"触发扫描: {' '.join(cmd)}")
        try:
            result = subprocess.run(
                cmd,
                capture_output=True,
                text=True,
                timeout=120,
            )
            if result.stdout:
                for line in result.stdout.strip().split('\n'):
                    if line:
                        log.info(line)
            if result.returncode != 0 and result.stderr:
                log.error(result.stderr)
        except subprocess.TimeoutExpired:
            log.error("扫描超时")
        except Exception as e:
            log.error(f"扫描失败: {e}")


def run_watcher(daemon=False):
    """运行监控"""
    log.info(f"启动监控: {KB_ROOT}")
    log.info(f"排除目录: {EXCLUDE_DIRS}")
    log.info(f"日志: {LOG_FILE}")

    event_handler = DataLibEventHandler(SCANNER_SCRIPT, TRIGGER_SCRIPT)
    observer = Observer()
    observer.schedule(event_handler, KB_ROOT, recursive=True)
    observer.start()

    log.info("监控已启动，按 Ctrl+C 停止")

    try:
        last_full_scan = 0
        while True:
            time.sleep(1)

            # 定期全量检查（每小时一次，兜底漏事件）
            now = time.time()
            if now - last_full_scan > 3600:
                log.info("定期全量检查...")
                event_handler.trigger_scan()
                last_full_scan = now

            # 处理待触发
            trigger_path = event_handler.get_pending_trigger()
            if trigger_path:
                event_handler.trigger_scan(trigger_path)

    except KeyboardInterrupt:
        log.info("收到停止信号")
        observer.stop()

    observer.join()
    log.info("监控已停止")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description='药品数据信息库监控')
    parser.add_argument('--daemon', action='store_true', help='后台运行')
    args = parser.parse_args()

    if args.daemon:
        import subprocess
        pid = subprocess.Popen(
            ['python3', __file__],
            cwd=SCRIPT_DIR,
            stdout=open(LOG_FILE, 'a'),
            stderr=subprocess.STDOUT,
        ).pid
        print(f"后台进程 PID: {pid}")
        print(f"日志: {LOG_FILE}")
    else:
        run_watcher(daemon=args.daemon)