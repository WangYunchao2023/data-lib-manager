---
name: data-lib-manager
version: 2.1.0
version_date: 2026-04-26
description: |
  药品数据信息库管理与检索工具。
  功能：双层索引（raw/derived）→ 索引构建 → 检测结果数值提取 → 多维度检索 → 自动触发 graphify 图谱更新
  触发条件：用户提到"查药品库"、"找某批号"、"查某药物检测数据"、"药品数据信息库检索"时使用。
  watchdog监控：检测到文件变化自动触发扫描，无需其它Agent/Skill调用触发脚本。
---

## 双层索引设计（v2.0.0 新增）

```
归档层（raw）   ← 原始信息、原始数据文件（仪器输出、原始记录等）
工作层（derived）← 汇总/处理后数据（汇总表、索引JSON、统计报告等）
```

**检索行为**：
- 默认只查 derived（汇总/处理后数据）—— 日常检索主力
- raw（原始数据）默认不展示，需要 `--show-raw` 显式请求
- 批号查询时，derived 文件在前，raw 文件通过 `--show-raw` 呈现

**判断规则**：
| 条件 | 类型 |
|------|------|
| 路径/目录含「原始数据」关键词 | raw |
| 文件名含「汇总/总结/统计/报告/索引」 | derived |
| `.json` / `.csv` 扩展名 | derived |
| 其他 | derived（默认）|

**目录示例**：
```
跟检数据/黄体酮预灌封注射液/有关物质/
├── 黄体酮预灌封注射液-有关物质跟检数据汇总.xlsx  ← derived
└── 有关物质原始数据/                              ← raw 目录
    ├── 20260423_LMS002-HPLC-有关物质-20260407-第一波.xlsm
    └── ...
```

# SKILL.md - 药品数据信息库管理器 (v1.2.0)

> 本 Skill 是「药品数据信息库」的核心管理工具。
> 负责：自动索引构建 + 多维度检索 + 图谱自动更新。
> **不负责内容写入**——内容由其它 Agent/Skill 写入指定位置后，触发本skill更新索引。

---

## 目录结构

```
药品数据信息库/
├── data_index.json              ← 全局索引（核心检索依据）
├── graphify-out/                ← 知识图谱
│   └── graph.json               ← 可查询关系图谱
└── [动态分类目录]                ← 由其它Agent写入
    ├── 非临床研究/
    ├── 跟检数据/
    ├── 申报沟通/
    └── 样品制备信息/
```

---

## 索引结构 (data_index.json)

```json
{
  "version": "1.0.0",
  "last_full_scan": "2026-04-24T18:00:00+08:00",
  "kb_root": "/home/wangyc/Documents/工作/0 库/药品数据信息库",
  "total_files": 12,
  "total_batches": 3,
  "entries": [
    {
      "id": "entry_xxxxxx",
      "drug": "黄体酮",
      "product": "预灌封注射液",
      "study_type": "跟检数据",
      "file_path": ".../黄体酮预灌封注射液/有关物质/xxx.xlsx",
      "relative_path": "跟检数据/黄体酮预灌封注射液/有关物质/xxx.xlsx",
      "file_type": "excel",
      "file_ext": ".xlsx",
      "file_size_kb": 1024,
      "last_modified": "2026-04-24T10:30:00+08:00",
      "content_hash": "sha256:...",
      "batches": ["LMS002"],
      "title": "黄体酮预灌封注射液-有关物质跟检数据汇总",
      "summary": "工作表: 汇总, 原始数据 | 列头: 批号, 有关物质(%), ...",
      "keywords": ["LMS002", "黄体酮", "预灌封注射液"],
      "sheets_or_fields": ["汇总", "原始数据"]
    }
  ],
  "batch_index": {
    "LMS002": {
      "batch_no": "LMS002",
      "drug": "黄体酮",
      "product": "预灌封注射液",
      "files": [
        {"file_path": "...", "file_name": "...", "study_type": "跟检数据", "file_type": "excel"}
      ],
      "test_items": ["有关物质", "含量"],
      "dates": ["20260407", "20260408", "20260420", ...]
    }
  }
}
```

---

## 多维度检索能力

| 检索维度 | 示例 | 说明 |
|---------|------|------|
| **--batch** | `--batch LMS002` | 按批号查全量信息（核心） |
| **--drug** | `--drug 黄体酮` | 按药物名筛选 |
| **--type** | `--type 跟检数据` | 按研究类型筛选 |
| **--test-item** | `--test-item 有关物质` | 按检测项目筛选 |
| **--file-type** | `--file-type excel` | 按文件类型筛选 |
| **--query** | `--query HPLC` | 全文关键词检索 |
| **--list-batches** | | 列出所有批次 |
| **--list-all** | | 列出所有文件 |
| **--stat** | | 显示统计信息 |

### 批号优先检索（最常用场景）

```bash
# 查某批号所有相关信息（含数值结果）
python3 data_lib_manager.py --batch LMS002

# 输出：
# 批号 LMS002 | 黄体酮预灌封注射液
# ─────────────────────────────
# 关联文件 (7 个)
#   • 黄体酮预灌封注射液-有关物质跟检数据汇总.xlsx
#   • 20260423_LMS002-HPLC-有关物质-20260422-第一波复检.xlsm
#
# 检测项目（推断）: 有关物质
# 涉及日期: 20260407, 20260408, 20260421, 20260422, 20260423
#
# 检测结果（已提取数值）:
#   子批 LMS002-260401-05:
#     总杂: 2026.04.22 [复检]: 0.05%
#     最大未知单杂: 2026.04.22 [复检]: 0.05%
#     杂质M: 2026.04.22 [复检]: 0.0%
#   子批 LMS002-260401-06:
#     总杂: 2026.04.22 [复检]: 0.06%
#     最大未知单杂: 2026.04.22 [复检]: 0.06%
#     杂质M: 2026.04.22 [复检]: 0.0%
#   子批 LMS002-260401-14:
#     总杂: 2026.04.22 [长期]: 0.2%  ← 警戒线附近
```

```bash
# 查某药物所有批次
python3 data_lib_manager.py --drug 黄体酮 --list-batches

# 查某检测项跨批次对比
python3 data_lib_manager.py --drug 黄体酮 --test-item 有关物质 --cross-batches
```

---

## 索引更新触发机制

### 自动触发（watchdog 监控，零代码依赖）

后台监控进程 `watch_data_lib.py` 监控整个库目录（递归），检测到任意新增/修改文件后，自动触发增量扫描 + graphify 图谱更新。

**watchdog 检测 → 自动增量扫描 → 自动 graphify 更新**

```bash
# 启动前台监控（测试用）
python3 watch_data_lib.py

# 启动后台监控（systemd 服务，开机自启）
# 复制服务文件
cp watch-data-lib.service ~/.config/systemd/user/
systemctl --user daemon-reload
systemctl --user enable watch-data-lib.service
systemctl --user start watch-data-lib.service

# 查看状态
systemctl --user status watch-data-lib.service

# 查看日志
tail -f /tmp/watch_data_lib.log
```

### 手动触发

```bash
# 增量扫描
python3 data_lib_scanner.py --quick

# 全量扫描
python3 data_lib_scanner.py --full

# 触发扫描（显式路径）
python3 trigger_scan.py --path /path/to/new_file.xlsx
```

---

## Graphify 图谱自动更新

```
写入触发 → data_lib_scanner.py --quick → 更新 data_index.json
                                          ↓
                                  graphify_job.py --enqueue（作业入队）
                                          ↓
                                  cron 每分钟检查 → --dequeue
                                          ↓
                                  更新 graphify-out/graph.json
```

```bash
# 查看图谱队列状态
python3 graphify_job.py --status

# 强制立即构建图谱
python3 graphify_job.py --run-now
```

---

## 文件类型解析支持

| 类型 | 解析方式 |
|------|---------|
| `.xlsx` / `.xlsm` | openpyxl 读工作表名 + 列头 |
| `.pdf` | opendataloader 提取全文 |
| `.pptx` / `.ppt` | python-pptx 提取幻灯片标题 |
| `.json` | 结构化字段提取 |
| `.csv` | 直接读列头 |
| 其他 | 文件名解析 |

---

## 批号提取规则

1. **文件名匹配** — 正则提取 `LMSxxx`、`Lot-xxx`、`批号xxx`、`20xxxxxx` 等格式
2. **Excel内容扫描** — 扫描含"批号"列的单元格，提取所有批号值
3. **路径推断** — 文件所在目录的父级药物名作为默认属性

---

## 依赖

| 工具 | 作用 |
|-----|------|
| `openpyxl` | Excel/xlsm 解析（内容 + 宽表结构） |
| `python-pptx` | PPT 解析 |
| `watchdog` | 文件系统监控，自动触发更新 |
| `graphify`（可选） | 知识图谱构建 |

---

## 检测结果数值提取

> ⚠️ **原则**：只提取原文存在的内容，不推测、不填补。温度、实验条件等未在原文中明确标注的信息不得添加。

扫描时自动从 Excel 宽表中提取结构化检测数值，生成 `test_results.json`：

```json
{
  "LMS002-260401-05": {
    "总杂": [{ "report_value": 0.05, "conditions": "高温", "test_date": "2026.04.22", ... }],
    "最大未知单杂": [{ "report_value": 0.05, "conditions": "高温", ... }],
    "杂质M": [{ "report_value": 0.0, ... }]
  }
}
```

支持项：最大未知单杂、总杂、杂质M/J/K/A/B 等数值型检测项，自动识别 考察条件（高温/长期）、复检状态、检测日期。

---

## 版本历史

| 版本 | 日期 | 变更 |
|------|------|------|
| **v1.2.0** | **2026-04-24** | **检测结果数值提取：Excel宽表解析，提取批号×检测项×结果×条件×日期** |
| v1.1.0 | 2026-04-24 | Add watchdog监控 + systemd服务 |
| **2026-04-26** | **v2.1.0：检测结果提取器重构为分离式架构（extractors/），支持独立提取器注册和跨区块元信息匹配** |
| **2026-04-25** | **v2.0.0：双层索引（raw/derived），检索默认只展示 derived，原始数据通过 --show-raw 呈现** |
| v1.0.0 | 2026-04-24 | 初始版本：索引构建 + 多维度检索 + graphify触发 |

---

## 配置项

```python
KB_ROOT = "/home/wangyc/Documents/工作/0 库/药品数据信息库"
INDEX_FILE = os.path.join(KB_ROOT, "data_index.json")
GRAPHIFY_OUTPUT = os.path.join(KB_ROOT, "graphify-out")
JOB_QUEUE_DIR = os.path.join(os.path.dirname(__file__), "..", "jobs")
```