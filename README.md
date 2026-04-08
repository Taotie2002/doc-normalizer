# Doc/Docx 文档格式标准化工具

[![Python Version](https://img.shields.io/badge/python-3.11%2B-blue)](https://www.python.org/)
[![License](https://img.shields.io/badge/license-MIT-green)](LICENSE)

基于《Doc/Docx 文档格式标准化工具 SRS V10.5》实现的工业级 Word 文档格式标准化工具。

## 核心功能

```
标准文档 ──[抽取]──▶ 格式描述文件 ──[应用]──▶ 标准化文档
                                    ↑
                              任意目标文档
```

| 功能 | 说明 |
|------|------|
| **Extract（抽取）** | 从标准文档自动识别并提取全部格式特征（样式、编号、页面设置等） |
| **Apply（应用）** | 将格式描述文件强制应用到任意目标文档 |
| **Diff（差异分析）** | 对比源文档与目标文档的格式差异 |
| **Batch（批量处理）** | 多文件批量应用，支持进度回调与并发控制 |
| **Rollback（一键回滚）** | 基于 batch_manifest 事务状态机的一键回滚 |

## 技术栈

| 类别 | 技术 | 说明 |
|------|------|------|
| Python | python-docx | Word 文档读写 |
| Python | lxml | XML 底层解析（高级样式/多级列表/分节属性） |
| Python | typer | CLI 框架 |
| Python | rich | 控制台高亮输出 |
| Python | pyyaml | YAML 格式描述文件读写 |
| Python | psutil | 内存探测与 OOM 防御 |

技术策略：简单段落操作用 python-docx，**高级样式（基于继承）、多级列表（abstractNum）、分节属性（sectPr）必须使用 lxml XPath**。

## 安装

```bash
pip install python-docx lxml pyyaml typer rich psutil pytest pytest-cov
```

或使用项目依赖文件：

```bash
pip install -r requirements.txt
```

## 快速开始

### 1. 抽取格式特征

```bash
python -m cli.main extract input.docx -o format.yaml --mode standard
```

- `--mode`：抽取模式
  - `minimal`：核心样式（Normal/Heading1-9）+ 页面设置
  - `standard`（默认）：段落/字符样式 + 多级列表 + 页面设置
  - `full`：全部样式 + 全部设置

### 2. 应用格式到目标文档

```bash
python -m cli.main apply format.yaml target.docx
```

**dry-run 模式**（仅生成差异报告，不修改文件）：

```bash
python -m cli.main apply format.yaml target.docx --dry-run
```

**样式冲突处理策略**：

```bash
# 保留更丰富的样式定义（默认）
python -m cli.main apply format.yaml target.docx --strategy source_wins

# 强制用格式描述文件覆盖
python -m cli.main apply format.yaml target.docx --strategy target_wins
```

### 3. 差异分析

```bash
python -m cli.main diff format.yaml target.docx --json
```

输出示例：

```json
{
  "differences": [...],
  "warnings": [...],
  "scope_limitation": "仅针对V1支持的对象类型"
}
```

### 4. 批量处理

```bash
python -m cli.main batch input_dir/ format.yaml --output-dir output_dir/ --concurrent 4
```

- `--concurrent`：最大并发数（默认基于可用内存自动计算）
- `--json`：JSON 格式输出

**批量处理的事务管理**：

- 状态机：`pending → processing → [success | failed] → [restored]`
- `batch_manifest.jsonl`：JSON Lines 格式状态文件
- 支持 **SIGINT 取消** + **一键回滚**

### 5. 回滚

```bash
# 查看可用备份版本
python -m cli.main backup-list target.docx

# 回滚到指定版本
python -m cli.main rollback target.bak --to-version 3
```

## CLI 命令参考

```
doc-normalizer extract <input> -o <output> [options]
doc-normalizer apply <format> <target> [options]
doc-normalizer diff <format> <target> [options]
doc-normalizer batch <input_dir> <format> [options]
doc-normalizer rollback <backup> [options]
doc-normalizer backup-list <target> [options]
```

| 命令 | 说明 | 关键参数 |
|------|------|---------|
| `extract` | 抽取格式特征 | `-o`, `--mode`, `--json`, `--quiet`, `--verbose` |
| `apply` | 应用格式 | `--dry-run`, `--strategy`, `--json`, `--quiet`, `--verbose` |
| `diff` | 差异分析 | `--json`, `--quiet`, `--verbose` |
| `batch` | 批量处理 | `--output-dir`, `--concurrent`, `--json`, `--quiet` |
| `rollback` | 回滚备份 | `--to-version` |
| `backup-list` | 列出备份 | `--json` |

## 项目结构

```
doc-normalizer/
├── cli/              # CLI 入口（typer）
├── extract/          # 格式抽取模块
├── apply/            # 格式应用模块
├── diff/            # 差异分析模块
├── convert/         # DOC→DOCX 转换模块（LibreOffice）
├── schema/          # 数据模型 + 异常定义
├── utils/          # 工具函数（内存估算/备份/批量处理）
└── tests/           # 测试套件
```

## 核心 API

### 抽取格式

```python
from pathlib import Path
from extract.extractor import extract_format

schema = extract_format(Path("standard.docx"), mode="standard")
```

### 应用格式

```python
from apply.applier import apply_format

result = apply_format(
    format_yaml=Path("format.yaml"),
    target_docx=Path("target.docx"),
    dry_run=False,
    strategy="source_wins"
)
```

### 差异分析

```python
from diff.xmldiff_analyzer import diff_analysis

report = diff_analysis(Path("format.yaml"), Path("target.docx"))
```

### 批量处理

```python
from utils.batch_processor import batch_process

result = batch_process(
    input_dir=Path("docs/"),
    format_yaml=Path("format.yaml"),
    output_dir=Path("output/"),
    concurrent=4,
)
```

## 技术特性

### OOXML rId 同步机制

修改样式时**必须同步校验并更新对应的关系ID (rId)**，增加 `relaExists` 校验。使用 lxml XPath 直接操作 `w:style` 节点，防止 python-docx 高级 API 覆盖。

### 内存估算与 OOM 防御

```
预估峰值 = max(文件大小MB × 10, 50MB)
安全并发数 = floor(可用内存MB / 预估峰值 × 0.8)
```

检测到内存压力过高时自动中止并回滚。

### 分级容错（DOC 转换）

| 优先级 | 场景 | 策略 |
|--------|------|------|
| P0 | 密码保护文档 | 直接拒绝 |
| P1 | 文档结构损坏 | 报告并跳过 |
| P2 | 宏/VBA 问题 | 尝试 strip-macros 后重试 |
| P3 | OLE 对象问题 | 尝试跳过 OLE 后重试 |
| P4 | 其他未知错误 | 标记需人工检查 |

### V-03 样式差异率断言

差异率 = 不一致段落数 / 总段落数，**阈值 < 1%**。

## V1 支持的样式范围

| 类别 | 包含内容 |
|------|----------|
| 段落样式 | Normal、Heading1-9、Title、Subtitle、Quote、List Bullet、List Number |
| 字符样式 | Default Paragraph Font、Emphasis、Strong、Hyperlink |
| 表格样式 | Table Normal、Table Grid |
| 页面样式 | Section Properties（分节属性） |
| 编号样式 | AbstractNum、Num（多级列表） |

> **排除项**：SmartArt、图表 (Chart)、OLE 嵌入对象 — V1 仅记录不处理，差异计算时排除。

## 测试

```bash
# 运行全部测试
pytest -v

# 运行 Edge Cases 测试
pytest tests/test_edge_cases.py -v

# 生成覆盖率报告
pytest --cov=. --cov-report=html --cov-report=term
```

## 性能基准

| 环境 | 配置 |
|------|------|
| CPU | 4-core Intel i5 及以上 |
| 内存 | 8GB |
| 磁盘 | SSD |

| 操作 | 基准配置 |
|------|----------|
| 抽取 10 页文档 | < 3 秒 |
| 应用 10 页文档 | < 5 秒 |
| 内存峰值 | < 500MB |

## 参考标准

| 标准号 | 标准名称 | 适用场景 |
|--------|----------|----------|
| GB/T 9704-2012 | 党政机关公文格式 | 政务文档页边距、字体、标题层级 |
| GB/T 7714-2015 | 参考文献著录规则 | 学术论文参考文献格式 |
| ECMA-376 | Office Open XML 文件格式 | 完整 OOXML 规范 |

## 许可证

MIT License

## 需求文档

本项目严格遵循《Doc/Docx 文档格式标准化工具 SRS V10.5》，文档编号：SRS-2026-001，版本：V10.5，日期：2026-04-07。
