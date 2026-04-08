# Doc/Docx 文档格式标准化工具
## 需求规格说明书

| 项目 | 内容 |
|------|------|
| **文档编号** | SRS-2026-001 |
| **版本** | V10.5 |
| **日期** | 2026-04-07 |
| **状态** | 送审（第二十五轮评审后修订） |

---

## 1. 概述

### 1.1 项目背景

日常办公中，Word 文档格式混乱是普遍痛点。不同来源的文档混在一起，格式不统一，影响阅读体验和专业形象。

### 1.2 项目目标

开发一个文档格式标准化工具，实现**"抽取-应用"**工作流：

```
标准文档 ──[抽取]──▶ 格式描述文件 ──[应用]──▶ 标准化文档
                                    ↑
                              任意目标文档
```

### 1.3 核心价值

- **一次定义，反复使用**：从标准文档抽取格式特征，生成可复用的格式描述文件
- **批量标准化**：将任意文档强行格式化为标准格式
- **完全受控**：格式描述文件可审查、可版本控制、可分享

---

## 2. 功能架构

### 2.1 核心功能：抽取（Extract）

从标准文档中自动识别并提取**全部格式特征**。

**抽取内容包括：**

| 类别 | 抽取项 | 说明 |
|------|--------|------|
| **页面设置** | 纸张大小/方向 | A4/Letter等 |
| | 页边距 | 上/下/左/右/装订线 |
| | 页码格式 | 位置、格式(1/X/罗马数字)、起始值 |
| | 奇偶页/首页不同 | titlePg设置 |
| **段落样式** | 内置段落样式 | Normal/Heading1-9等 |
| | 自定义段落样式 | 用户定义的样式 |
| | 样式属性 | 字体、字号、颜色、行距、缩进、间距、边框、底纹 |
| **字符样式** | 字符样式 | 字符级别的样式定义 |
| **列表/编号** | 多级列表定义 | abstractNum完整定义 |
| | 列表与样式绑定 | 级别→样式映射 |
| | 编号格式 | decimal/roman/alpha/中文编号 |
| **表格样式** | 表格样式 | 边框、底纹、对齐 |
| | 单元格样式 | 边框、边距、底纹 |
| | 嵌套规则 | 嵌套深度限制（统一为5层） |
| **图片/对象** | 文字环绕模式 | wrap-none/square/top-bottom等 |
| | 图片默认样式 | 边框、边距 |
| **脚注/尾注** | 位置 | pageBottom/sectEnd等 |
| | 编号格式 | decimal/roman/alpha |
| **文档结构** | 分节属性 | 分节符类型、页眉页脚关系 |
| | 大纲级别 | 各标题的大纲级别 |
| **修订与批注** | 修订模式 | Track Changes 保留/接受/拒绝 |
| | 批注 | 批注内容保留 |

### 2.2 核心功能：应用（Apply）

将格式描述文件中的格式特征**强制应用**到目标文档。

**正确处理流程：**

```
目标文档
    ↓
[前置检查]
    ├── 磁盘空间检查（≥ 3x 文件大小）
    └── 权限检查
    ↓
[步骤1：备份原文件]
    ├── 创建完整备份副本（.bak）
    ├── 计算备份校验和（SHA-256）
    └── 验证备份完整性
    ↓
[步骤2：结构完整性检查]
    ├── 备份文件可读性验证
    ├── 原始文档结构签名
    └── （此时可恢复原状）
    ↓
[步骤3：内容处理]
    ├── 样式映射
    ├── 格式应用
    └── 列表编号标准化
    ↓
[步骤4：验证]
    ├── 结构完整性验证
    └── 生成处理报告
    ↓
[成功] 原子替换原文件，删除备份（可选保留）
[失败] 从备份恢复，删除临时文件
```

### 2.3 辅助功能

| 功能 | 说明 |
|------|------|
| **格式描述文件管理** | 创建/编辑/导入/导出/版本管理 |
| **批量处理** | 多个文档批量应用同一格式描述**，支持进度回调接口和取消机制** |
| | 并发控制：最大并发数结合可用内存动态调整 |
| **转换报告** | 输出详细的转换结果和警告 |
| **格式差异分析** | 对比源文档与目标文档的格式差异 |
| **可选GUI模式** | Electron/Web图形界面（V2支持） |
| | 可视化对比报告（高亮显示差异位置） |

**进度回调接口定义：**

```python
def progress_callback(current: int, total: int, message: str) -> bool:
    """返回True继续处理，返回False取消处理"""
```

**取消机制：**

> **支持通过cancellation token或SIGINT信号取消处理，取消后从备份恢复已完成文件**

### 2.4 CLI接口规格

```
doc-normalizer extract <input:Path> -o <output:Path>
doc-normalizer apply <format:Path> <target:Path> [--dry-run] [--json] [--quiet] [--verbose]
doc-normalizer diff <format:Path> <target:Path> [--json] [--quiet] [--verbose]
doc-normalizer batch <input_dir> <format.yaml> [--output-dir <output_dir>] [--concurrent <num>] [--json] [--quiet]
doc-normalizer rollback <backup_file> [--to-version <version>]
doc-normalizer backup-list <target.docx>
```

| 命令 | 说明 |
|------|------|
| batch | 批量处理目录下所有.docx文件 |
| rollback | 回滚到指定备份版本 |
| backup-list | 列出可用备份版本 |

| 参数 | 说明 |
|------|------|
| --json | JSON格式输出 |
| --quiet | 仅输出错误 |
| --verbose | 详细输出（含调试信息）|

---

## 3. 详细功能需求

### 3.1 抽取功能（Extract）

#### F-01 标准文档解析

**输入**：标准 .docx 文档（已规范化的文档）

**输出**：格式描述文件（.yaml）

**解析内容**：
- document.xml（正文内容树）
- styles.xml（全部样式定义）
- numbering.xml（编号列表定义）
- settings.xml（文档设置）
- headers/footers.xml（页眉页脚）
- sectPr（分节属性）
- comments.xml（批注）
- trackRevisions（修订记录）

### 3.2 全局配置框架

格式描述文件遵循统一的 YAML Schema，具体完整定义见9.3 节全局YAML Schema。

#### F-02 样式识别（增强）

**多策略识别矩阵：**

| 策略 | 权重 | 说明 |
|------|------|------|
| outlineLvl | 0.30 | 大纲级别（最可靠） |
| 样式名正则 | 0.35 | `(?i)(heading|标题|h)[1-9]` 匹配 |
| 字号/加粗 | 0.15 | 字号>14pt + 加粗 |
| 段落间距 | 0.10 | 段前/段后间距异常 |
| 位置上下文 | 0.10 | 文档前20%且独占一行 |

**权重值可通过style_weights配置项自定义**

> **权重矩阵阈值**：Score > 0.8 确认为目标样式
> **归一化策略**：使用min-max归一化

**置信度阈值：**

| 置信度 | 分值 | 处理策略 |
|--------|------|----------|
| 高置信度 | ≥ 0.8 | 直接应用样式 |
| 中置信度 | 0.6-0.8 | 输出候选样式，用户确认后应用 |
| 低置信度 | < 0.6 | **弃权**，触发兜底策略 |

**样式丰富度量化标准：**

| 维度 | 属性项 | 权重 |
|------|--------|------|
| 字体属性 | 字族、字号、粗细、斜体、下划线、颜色、字符间距 | 1.0 |
| 段落属性 | 对齐、行距、缩进、段前间距、段后间距、边框、底纹 | 1.0 |
| 列表属性 | 编号格式、前缀、后缀、缩进级别 | 0.8 |

- **样式得分** = Σ(各维度属性数 × 权重)
- **source_wins判定**：保留得分更高的样式定义

**兜底策略（用户可配置）：**
| 策略 | 说明 |
|------|------|
| `preserve_original` | 保留原文档样式，不做修改 |
| `apply_default` | 应用"正文默认样式" |
| `mark_for_review` | 标记"待人工处理"，不阻断流程 |

**支持统计缓存机制，可配置learned_patterns或LRU策略提升长期准确率**

#### F-03 格式描述文件生成

**文件格式**：YAML

**抽取模式及默认配置：**

| 模式 | 默认包含 | 默认排除 |
|------|----------|----------|
| minimal | 核心样式（Normal/Heading1-9）、页面设置 | 未使用样式、自定义样式 |
| standard | 段落样式、字符样式、多级列表、页面设置 | 文档主题、修订标记 |
| full | 全部样式、全部设置、元数据 | 无 |

### 3.3 应用功能（Apply）

#### F-04 样式标准化

**处理逻辑**：
1. 解析目标文档的所有样式
2. 与格式描述文件对比
3. 按映射规则应用目标样式
4. 无对应样式时创建新样式

**支持--dry-run参数，仅生成差异报告不修改文件**

> **OOXML rId同步机制**：修改样式时必须同步校验并更新对应的关系ID(rId)，增加relaExists校验

**样式命名规则**：按格式描述文件中的样式名直接创建，同时避免与目标文档现有样式重名（若重名则自动加后缀区分）

**冲突处理策略（V1仅支持两种）：**
| 策略 | 说明 |
|------|------|
| `source_wins` | 保留目标文档中更丰富的样式定义（基于样式得分）。**当source和target样式得分相同时，默认target_wins作为tiebreaker** |
| `target_wins` | 强制用格式描述文件覆盖 |

#### F-05 列表/编号标准化

**处理逻辑**：
1. 检测手动编号（高置信度模式）
2. 检测精度要求：≥90%，假阳性率<5%
3. 高风险操作（删除/覆盖）需用户确认
4. 低风险操作自动放行

#### F-06 表格标准化

**处理逻辑**：
1. 应用表格默认样式
2. 处理嵌套表格（**嵌套深度限制：5层**，从外层表格开始计数）
3. 跨页时重复表头：默认重复1行，支持用户配置表头重复行数

#### F-07 页面设置标准化

**分节处理范围：**
| 策略 | 说明 |
|------|------|
| `all_sections` | 统一应用到所有节 |
| `first_section_only` | 仅处理第一节 |

**跨节冲突处理：**
- 以当前节样式为准
- 全局样式作为fallback
- 检测到异构节设置时**警告**

#### F-08 目录（TOC）处理

**TOC处理策略：**

| 配置项 | 说明 |
|--------|------|
| `auto_refresh` | 标准化后自动刷新目录 |
| `style_control` | 目录标题样式受格式描述文件控制 |
| `page_number_tolerance` | 刷新导致页码变化允许范围：page_number_tolerance改为可配置项，默认±2页 |
| `inconsistency_action` | 不一致时的处理：warning_with_suggestion |
| **超出tolerance范围时** | 提示用户手动调整，或强制刷新并记录 |

#### F-09 修订模式处理

**处理策略（用户可选）：**

| 策略 | 说明 | 风险 |
|------|------|------|
| `preserve` | 保留所有修订标记 | 格式可能不一致 |
| `accept_all` | 接受所有修订，删除修订标记 | 不可逆 |
| `reject_all` | 拒绝所有修订，删除修订标记 | 不可逆 |

#### F-10 批注处理

**处理策略：**
- 保留批注内容
- 可选：统一作者名为"标准化工具"
- 检测到密码保护文档时**拒绝处理**

**批量处理配置入口：**
- **全局配置**：批量处理时统一使用的批注处理策略
- **单文档配置**：针对单个文档覆盖全局配置

### 3.4 内容完整性检查

#### F-11 完整性校验

**检查方法（基于结构签名验证）：**

> **结构完整性验证**：使用Schema校验document.xml关键字段，包含轻量级验证规则

| 检查项 | 方法 | 处理策略 |
|--------|------|----------|
| 结构完整性 | 检查styles/numbering/theme签名 | error → 中止 |
| 关键元素数量 | 表格/图片/公式数量一致性 | error → 中止 |
| 超链接 | 链接有效性检查 | warning → 报告 |
| 书签 | 书签完整性检查 | warning → 报告 |
| 页眉页脚 | 内容一致性 | warning → 报告 |
| 目录 | TOC与实际标题一致性 | warning → 建议刷新 |

**允许的变更（白名单）：**
- `whitespace_normalization`：空格规范化
- `soft_hyphen_removal`：删除软连字符
- `bookmark_ref_update`：书签引用更新

**不一致级别定义：**
| 级别 | 说明 | 处理 |
|------|------|------|
| error | 结构丢失或严重错误 | 中止处理，返回错误 |
| warning | 格式变更 | 生成详细报告，用户确认 |
| info | 轻微变更或建议 | 仅记录日志 |


### 3.5 备份与回滚

### 3.5.1 批量事务状态管理（batch_manifest）

**批量处理文件格式**：
- 批量处理时必须在输出目录生成 `batch_manifest.json`
- 文件格式：JSON Lines（每行一个文件记录，便于追加）

**状态机**：
```
pending → processing → [success|failed] → [restored]
```

**取消策略**：
- 接收到SIGINT时，中止当前文件
- 支持基于manifest的事务级回滚
- 全部回滚或保留已完成用户可选


#### F-12 自动备份

**备份协议：**

**关键要求：**
1. **先写临时文件，再原子替换**：确保原文件在备份失败时不受影响
2. **预检查磁盘空间**：可用空间 ≥ 3倍文件大小
3. **备份后校验**：计算SHA-256，确认备份完整性
4. **失败即中止**：任何备份失败都直接退出，不继续处理
5. **网络超时**：UNC路径支持30秒超时+2次重试

#### F-13 一键回滚

**回滚能力：**
- 一键恢复到处理前状态
- 保留最近 N 个版本（默认10个）
- 超过保留期后自动清理

### 3.6 字体回退策略

#### F-14 字体回退

**字符检测范围：**
- **仅检测本次标准化修改涉及的字符**，而非全文档字符
- 检测目标：格式描述文件中指定字体对应的字符

**兜底机制：**
- 最后追加 Last Resort 字体
- 任何字体失败时报告具体缺失字符
- 避免静默替换为乱码字体

**性能约束**：禁止运行时逐字符校验Unicode字形库（O(n)复杂度过高）。

**字体检测降级策略**：
1. 系统级字体存在性检测（检查字体文件是否存在）
2. 回退链完整性验证
3. 生僻字检测引入`strict_font_check`配置项，默认关闭（V2支持）


### 3.7 .doc格式转换

#### F-15 .doc转换容错

**LibreOffice转换失败处理策略：**

| 等级 | 场景 | 处理策略 |
|------|------|----------|
| P0 | 密码保护文档 | 直接报告"不支持加密文档"，跳过 |
| P1 | 文档结构损坏 | 报告"文档损坏"，跳过 |
| P2 | 宏/VBA问题 | 尝试strip-macros后重试 |
| P3 | OLE对象问题 | 尝试跳过OLE后重试 |
| P4 | 其他未知错误 | 记录日志，标记"需人工检查" |

**重试机制：**
- 首次失败 → 记录详细错误
- 5分钟后重试1次
- 第二次失败 → 标记失败，通知用户

**备选方案：**
1. 优先：LibreOffice
2. 备选：unoconv（基于LibreOffice）
3. 极端：Pandoc

### 3.8 格式描述文件管理

#### F-16 配置导入/导出

- 从 .yaml 文件导入格式描述
- 导出当前格式描述为 .yaml 文件
- 支持 JSON 格式导出

#### F-17 配置模板

**预设模板：**

| 模板名称 | 适用场景 |
|----------|----------|
| gb9704 | 党政机关公文（GB/T 9704-2012） |
| academic | 学术论文（GB/T 7714-2015） |
| corporate | 企业内部文档 |
| iso9001 | ISO质量管理体系文档 |


### 3.9 格式差异分析

#### F-19 差异对比

**功能**：对比源文档与格式描述的差异

**输出**：
```json
{
  "differences": [...],
  "warnings": [...],
  "scope_limitation": "仅针对V1支持的对象类型"
}
```

**可视化报告**：
- 高亮显示差异位置
- 差异类型分类（样式/布局/内容）
- 支持导出为HTML格式

---

## 4. 非功能需求

### 4.1 性能要求

**性能基准：**

| 环境 | 配置 |
|------|------|
| CPU | 4-core Intel i5 及以上 |
| 内存 | 8GB |
| 磁盘 | SSD |

**最低可运行配置：**

| 参数 | 最低配置 |
|------|----------|
| CPU | 双核 2GHz |
| 内存 | 4GB |
| 磁盘 | HDD |

> 注：最低配置下性能可能下降，批量处理建议使用基准配置

**压力测试定义：**

| 参数 | 值 |
|------|-----|
| 页数 | 1000页 |
| 内容类型 | text_heavy（文本为主） |
| 每页对象数 | 平均5个（图片/表格） |
| 最大堆内存 | 4GB |
| 系统内存 | 8GB |
| OOM判定 | MemoryError 或 系统swap使用率>50% |

**具体性能指标：**
- **10MB文档处理 < 3秒**
- **100MB文档处理 < 30秒**

**性能指标：**

| 操作 | 基准配置 | 最低配置（估算） |
|------|----------|-----------------|
| 抽取10页文档 | < 3秒 | < 8秒 |
| 应用10页文档 | < 5秒 | < 12秒 |
| 内存峰值 | < 500MB | < 1GB |
| 1000页文档 | 不OOM | 可能OOM |
| 1000页峰值内存 | max(页面数×每页估算MB, 500MB) | 动态限制 | |
| 最大并发数 | max_concurrent = floor(可用内存MB / 预计单文档峰值MB)**，建议乘以0.8安全系数，即 max_concurrent = floor(可用内存MB / 预计单文档峰值MB * 0.8)** |
| 经验常数估算 | 内存估算公式：
```python
with zipfile.ZipFile(docx_path) as zf:
    uncompressed = sum(f.file_size for f in zf.infolist())
    estimated_peak_mb = (uncompressed / 1024 / 1024) * 5  # DOM开销系数5
max_concurrent = floor(available_memory_mb / estimated_peak_mb * 0.8)
```
预计单文档峰值MB = max(输入文件大小MB × 10, 50MB) |
| CPU并发规则（可选） | max_workers = cpu_count() × 系数 |

**并发策略算法：明确使用ThreadPoolExecutor（I/O密集型）或multiprocessing（CPU密集型），并明确线程数量配置策略**

**OOM后的应急处理策略：**
1. **中断处理**：检测到OOM立即中止当前处理
2. **恢复备份**：自动从备份恢复原文档
3. **提示用户**：提示用户切换到更低基准的配置（如减少并发数、降低堆内存上限）

### 4.2 推荐技术栈

| 类别 | 技术 | 说明 |
|------|------|------|
| Python | python-docx | Word文档读写 |
| Python | lxml | XML解析 |
| Python | xmldiff | 差异分析模块（备选：Python标准库difflib） |
| Python | zipfile | .docx ZIP包处理 |

### 4.3 兼容性

- 输入/输出：.docx（Microsoft Word 2016+兼容）
- 可选输入：.doc（通过LibreOffice转换）**，最低版本要求7.6+**
- 输出文件兼容 WPS Office

**WPS专属样式处理策略：**
- WPS专属样式（如WPS标题、WPS正文）映射为标准样式
- 映射规则：WPS标题 → Heading1-9（按大纲级别）、WPS正文 → Normal

### 4.4 安全性

**安全加固：**

| 安全项 | 措施 |
|--------|------|
| XXE攻击 | XML解析时禁用外部实体（`resolve_entities: false`） |
| Billion Laughs攻击 | XML嵌套限制（`max_nesting_depth: 100`）、实体扩展限制（`max_expansion_size: 10MB`） |
| 宏处理 | VBA宏自动剥离，不保留占位提示 |
| 带宏保护文档 | 拒绝处理，需解锁后剥离宏 |
| ActiveX | 建议剥离 |
| 配置文件 | 禁止动态执行 |
| 路径安全 | 防路径遍历，路径标准化+白名单 |
| 路径安全-白名单 | **默认范围**：本地磁盘（`C:\`等）+ 指定网络路径（UNC路径） |
| 元数据清理 | 抽取时去除作者/公司敏感信息 |
| 元数据白名单 | 允许保留部分非敏感元数据（如文档创建时间） |

---

## 5. 技术实现约束 (📌 Implementation Contract)（Implementation Contract）

### 5.1 技术栈锁定

```yaml
language: python
python_version: 3.11+
dependencies:
  - python-docx
  - lxml
  - pyyaml
  - typer
  - rich
cli_framework: typer
testing: pytest
```

> **技术栈分层策略**：简单段落操作用python-docx，高级需求必须通过lxml直接解析OOXML命名空间（如w:num、w:sectPr）

### 5.2 项目目录结构

```
doc-normalizer/
├── cli/          # 命令行入口
├── extract/       # 抽取模块
├── apply/         # 应用模块
├── diff/         # 差异分析模块
├── convert/      # 格式转换模块
├── schema/       # YAML Schema定义
├── utils/        # 工具函数
└── tests/        # 测试用例
```

### 5.3 核心函数接口定义

```python
@dataclass
class FormatSchema:
    version: str                    # Schema版本
    metadata: Dict[str, Any]       # 文档元信息
    styles: List[StyleDef]        # 样式定义
    numbering: List[NumberingDef] # 编号定义
    page_setup: PageSetup          # 页面设置

@dataclass
class ApplyResult:
    success: bool
    modified_elements: int
    warnings: List[str]
    backup_path: str
    report_path: Path
    error: Optional[str] = None

@dataclass
class BatchResult:
    total: int
    success: int
    failed: int
    results: List[ApplyResult]

@dataclass
class DiffReport:
    source_style_count: int
    target_style_count: int
    differences: List[Dict]

def extract_format(input_docx: Path, mode: str = "standard") -> FormatSchema:
    """从标准文档抽取格式"""

def apply_format(format_yaml: Path, target_docx: Path, dry_run: bool = False) -> ApplyResult:
    """应用格式到目标文档"""
    ...

```

**StyleDef（样式定义）：**
```python
@dataclass
class StyleDef:
    style_id: str                # 样式ID
    name: str                    # 样式名称
    type: str                   # paragraph | character | table | numbering
    font_name: str              # 字体名称
    font_size_pt: float         # 字号(磅)
    bold: bool                  # 是否粗体
    italic: bool                # 是否斜体
    underline: bool             # 是否下划线
    color_rgb: str              # 颜色(RGB)
    alignment: str              # 对齐方式
    based_on: Optional[str] = None  # 父样式ID（如"Normal"）
    ui_priority: Optional[int] = None  # 样式排序优先级
```

**NumberingDef（编号定义）：**
```python
@dataclass
class NumberingDef:
    abstract_num_id: str         # 抽象编号ID
    levels: int                 # 级别数
    format: str                # decimal | lowerLetter | upperLetter | chineseCounting
    start_at: int              # 起始编号
```

**PageSetup（页面设置）：**
```python
@dataclass
class PageSetup:
    paper_size: str             # A4 | Letter
    orientation: str            # portrait | landscape
    top_margin_mm: float      # 上边距(mm)
    bottom_margin_mm: float   # 下边距(mm)
    left_margin_mm: float     # 左边距(mm)
    right_margin_mm: float    # 右边距(mm)
```

### 5.4 核心函数签名

```python
def extract_format(input_docx: Path, mode: str = "standard") -> FormatSchema:
    """从标准文档抽取格式"""

def apply_format(format_yaml: Path, target_docx: Path, dry_run: bool = False) -> ApplyResult:
    """应用格式到目标文档"""
    ...

def diff_analysis(format_yaml: Path, target_docx: Path) -> DiffReport:
    """生成差异分析报告"""
    ...

```

### 5.5 错误模型定义

```python
class NormalizerError(Exception):
    """基础异常类"""

class StructureError(NormalizerError):
    """结构相关错误"""

class FormatError(NormalizerError):
    """格式相关错误"""

class ConversionError(NormalizerError):
    """转换相关错误"""
```

### 5.6 日志规范

- **日志级别**：DEBUG / INFO / WARNING / ERROR
- **日志格式**：`[时间] [级别] [模块] 消息`
- **关键节点必须记录**：
  - 抽取/应用/差异分析开始与结束
  - 备份与回滚操作
  - 错误与异常
  - 批量处理进度

### 5.7 单元测试规范

- **框架**：pytest
- **覆盖率要求**：核心模块 ≥ 80%
- **测试用例命名**：`test_<模块>_<场景>`

**Edge Cases极端测试用例：**
- 空文档处理
- 超大文档（内存边界）处理
- 非法嵌套结构处理
- 编码异常处理
- 跨版本兼容性测试

---

## 6. 复杂对象处理

### 6.1 对象分类处理

| 对象类型 | 处理策略 | V1支持 | 风险等级 |
|----------|----------|--------|----------|
| 图片/剪贴画 | 内联保留，样式映射 | ✅ | - |
| 表格 | 表格样式独立系统 | ✅ | - |
| 数学公式(OMML) | 保留XML，仅调整外围格式 | ✅ | 中 |
| SmartArt | **保持布局、线型、标注样式不变；字体允许随图面统一调整** | ⚠️ | 高 |
| 图表(Excel嵌入) | 保留数据源引用，图表样式V2支持 | ⚠️ | 高 |
| OLE对象 | **仅记录，不处理内容** | ⚠️ | 低 |

**OLE对象记录内容：**

| 记录项 | 说明 |
|--------|------|
| 对象类型 | OLE类名（如Excel.Sheet、Adobe Acrobat Document） |
| 位置 | 所在段落/页面 |
| 尺寸 | 宽度、高度 |
| 链接状态 | 链接还是嵌入 |
| 处理状态 | "保留原状，未标准化" |

### 6.2 V1核心样式范围

**V1明确支持的样式类别：**

| 类别 | 包含内容 |
|------|----------|
| 段落样式 | Normal、Heading1-9、Title、Subtitle、Quote、List Bullet、List Number |
| 字符样式 | Default Paragraph Font、Emphasis、Strong、Hyperlink |
| 表格样式 | Table Normal、Table Grid |
| 页面样式 | Section Properties（分节属性） |
| 编号样式 | AbstractNum、Num（多级列表） |

> 注：脚注样式、尾注样式、题注样式V2支持

### 6.3 分期交付计划

| 阶段 | 支持内容 |
|------|----------|
| V1 | 图片、表格、公式（OMML）、核心样式（见6.2） |
| V2 | SmartArt简化支持、图表样式、脚注/尾注样式 |
| V3 | OLE对象完整支持 |

---

## 7. 验收标准

### 7.1 功能验收

| 编号 | 验收项 | 通过条件 |
|------|--------|----------|
| V-01 | 标准文档解析 | 正确读取.docx文件 |
| V-02 | 格式特征抽取 | 样式识别准确率≥95%（人工抽检50个样本**，需覆盖不同文档类型、长度分布、复杂程度**） |
| V-03 | 样式映射应用 | 与标准文档格式差异<1%**(差异<w:p>数/总<w:p>数，<w:p>定义为OOXML paragraph级别)** |
| | | **范围限制**：仅针对V1支持的对象类型 |
| | | **排除条款**：包含SmartArt/图表/OLE的文档，差异计算时排除 |
| | | **注**：差异统计默认按**段落数**统计 |
| V-04 | 列表编号标准化 | 多级列表正确应用，手动编号检测准确率≥90%**，验证样本随机抽取100个** |
| | | **检测样本选取规则**：随机抽取100个手动编号样本 |
| V-05 | 表格样式标准化 | 表格样式统一，嵌套深度限制（5层）生效 |
| V-06 | 页面设置标准化 | 页边距误差<0.5mm，页码位置偏差<2mm**，自动化验证使用python-docx直接验证或LibreOffice导出PDF后比对坐标** |
| | |  |
| V-07 | 配置导入/导出 | .yaml文件正确读写 |
| V-08 | 批量处理 | 多文件批量应用成功 |
| V-09 | 转换报告 | 警告信息准确率≥90% |
| | | **虚假警告定义**：对正常格式的误判、重复警告 |
| | | **统计样本**：随机抽取100个警告样本，人工判定 |
| V-10 | 备份回滚 | 处理前自动备份，一键回滚成功 |
| V-11 | 修订模式 | Track Changes接受/拒绝/保留正确执行 |
| V-12 | 字体回退 | 缺失字体时正确fallback，不产生乱码 |
| | | **乱码判定标准**：无□/�等占位符、字符显示完整 |

### 7.2 质量验收

| 验收项 | 通过条件 |
|--------|----------|
| 格式兼容 | 输出文件被Word/WPS正常打开 |
| 内容完整 | 格式修改不丢失原有内容 |
| 处理性能 | 基准配置下10页文档<5秒 |
| 内存控制 | 基准配置下1000页文档不OOM |

---

## 8. 参考标准

| 标准号 | 标准名称 | 适用场景 | 适用条款 |
|--------|----------|----------|----------|
| GB/T 9704-2012 | 党政机关公文格式 | 政务文档 | 页边距、字体、标题层级 |
| GB/T 7714-2015 | 参考文献著录规则 | 学术论文 | 参考文献格式 |
| ECMA-376 | Office Open XML 文件格式 | 技术实现参考 | 完整XML规范 |

---

## 9. 附录

### 9.1 术语表

| 术语 | 定义 |
|------|------|
| 抽取(Extract) | 从标准文档识别并提取格式特征 |
| 应用(Apply) | 将格式描述文件中的格式强制应用到目标文档 |
| 格式描述文件 | YAML格式的文件，记录所有格式特征 |
| 多级列表 | 支持多层层级的编号列表 |
| 题注(Caption) | 图片/表格/公式的编号标题 |
| 修订模式(Track Changes) | 文档的修改历史记录 |
| 结构完整性检查 | 基于文档结构的签名验证，而非字符数比对 |
| 样式丰富度 | 基于属性数量和权重的样式完整性得分 |
| 高风险操作 | 可能导致数据丢失或不可逆变更的操作 |
| 高风险操作典型场景举例 | 手动编号删除/覆盖、修订全部接受/拒绝 |
| abstractNum | OOXML编号定义元素，定义多级列表的完整结构和格式 |
| sectPr | OOXML分节属性元素，定义页面布局、页眉页脚、分节符等分节相关属性 |
| titlePg | OOXML样式属性，表示"首页不同"设置，控制首页是否使用独立的页眉页脚 |
| wrap-none | OOXML文字环绕模式，表示文字不环绕图片/对象，对象独立成行 |

### 9.2 评审记录

#### 9.2.1 第三轮评审意见处理记录

| 评审编号 | 问题 | 团队判断 | 吸收情况 |
|----------|------|----------|----------|
| 1 | 样式丰富度量化 | 部分接受 | 已定义量化指标和权重 |
| 2 | 中文编号检测 | 接受 | 已扩展正则覆盖 |
| 3 | 嵌套深度矛盾 | 接受 | 统一为5层 |
| 4 | 修订合规权限 | 部分接受 | 明确同意按钮+开关；存储路径为实现细节 |
| 5 | 字体检测范围 | 接受 | 仅检测本次修改涉及字符 |
| 6 | 最低配置 | 接受 | 已补充双核/4GB最低配置 |
| 7 | .doc转换容错 | 接受 | 分级容错策略 |
| 8 | 宏处理规则 | 反驳 | 占位提示是实现策略 |
| V-03 | 差异计算 | 反驳 | "<1%"是行业通行表述 |
| V-06 | 检测工具 | 部分接受 |  |
| V1核心样式 | 范围不明 | 接受 | 已明确5.2节具体类别 |
| SmartArt冲突 | 字体可能被改 | 部分接受 | 改为"保持布局不变，字体允许调整" |
| OLE记录内容 | 记录什么 | 接受 | 已明确记录内容清单 |

#### 9.2.2 第四轮评审意见处理记录

| 评审编号 | 问题 | 团队判断 | 吸收情况 |
|----------|------|----------|----------|
| 1 | V-03差异计算方式不明确 | 接受 | 补充 **(差异<w:p>数/总<w:p>数)** |
| 2 | V-02抽检样本覆盖不足 | 接受 | 补充 **，需覆盖不同文档类型、长度分布、复杂程度** |
| 3 | V-04手动编号验证样本来源不明 | 接受 | 补充 **，验证样本随机抽取100个** |
| 4 | V1/V2分期交付内容需确认 | 接受 | 确认V1为图片/表格/公式/核心样式，V2为SmartArt/图表/脚注尾注 |
| 5 | LibreOffice版本要求不明确 | 接受 | 补充 **，最低版本要求7.6+** |

#### 9.2.3 第五轮评审意见处理记录

| 评审编号 | 问题 | 团队判断 | 吸收情况 |
|----------|------|----------|----------|
| 1 | 术语表缺少OOXML术语 | 接受 | 添加abstractNum、sectPr、titlePg、wrap-none |
| OLE记录内容 | 记录什么 | 接受 | 已明确记录内容清单 |



### 9.3 实现参考指南

#### F-05 手动编号检测（示例正则）

以下为手动编号检测参考正则表达式：

```regex
# 阿拉伯数字体系
^[0-9]+[.、)]

# 中文数字体系
^[一二三四五六七八九十百]+[.、]\s
^（[一二三四五六七八九十百]+）\s
^[\u4e00-\u9fa5]{1,3}[.、]\s

# 天干地支体系
^[甲乙丙丁戊己庚辛壬癸]+[.、]\s
^（[甲乙丙丁戊己庚辛壬癸]+）\s

# 罗马数字
^[IVXLCDM]+[.、)]\s
```

#### F-09 修订模式处理（示例配置）

以下为合规模式（法律/金融行业）参考配置：

```yaml
track_changes:
  policy: accept_all
  compliance:
    require_explicit_consent: true      # 必须显式点击同意按钮
    consent_text: "我理解这将永久接受所有修订，原始编辑历史将丢失"
    audit_log: true                     # 记录操作者、时间、文件指纹
    create_audit_trail_document: true  # 生成修订摘要报告
    log_retention_days: 365             # 日志保留周期（年）
    log_format: "JSON"                  # 日志格式
```

> 注：审计日志的存储路径是实现细节，不在规范中定义

#### F-12 自动备份（示例配置）

以下为备份协议参考配置：

```yaml
backup_protocol:
  atomicity:
    strategy: "write_to_temp_then_swap"
    temp_location: "same_directory"
    
  validation:
    pre_check:
      disk_space: ">= 3x file_size"
    post_verify:
      checksum: "SHA-256 match"
      
  failure_action: "abort_before_any_change"
  
  network_timeout:
    connect_timeout: 30s
    retry_count: 2
```

#### F-14 字体回退（示例配置）

以下为字体替换参考配置：

```yaml
font_fallback:
  方正小标宋简体:
    chain:
      - "Source Han Serif CN"
      - "SimSun"
      - "Noto Serif CJK SC"
    final_fallback: "Noto CJK SC Regular"
  strict_mode:
    enabled: false
    on_failure: "error_with_missing_glyphs_list"
  # 通用中文字体回退链
  font_fallback_cn:
    chain:
      - "微软雅黑"
      - "宋体"
      - "SimSun"
      - "Noto Serif CJK SC"
```

#### 全局YAML Schema（示例）



格式描述文件完整Schema定义如下（示例配置）：

```yaml
extraction_rules:
  mode: "standard"  # minimal | standard | full
  include:
    - styles_in_use: true
    - core_layout: true
    - numbering_definitions: true
    - page_settings: true
    - section_properties: true
  exclude:
    - unused_styles: true
    - revision_markers: false
    - author_metadata: true

config_validation:
  schema_version: "1.0"
  strict_parsing: true
  type_checking: true
  
  constraint_validation:
    font_size_range: "6pt-200pt"
    margins_min: "5mm"
    nesting_depth_max: 5        # 统一为5层
```

---

## 10. 附录：MoSCoW优先级说明

**V1所有需求均为 Must 级别。**

> 本工具V1版本采用MoSCoW优先级标注，其中标注为Must的需求为发布门槛，Should/Could/Won't需求可在后续版本迭代中实现。当前V1版本所有功能需求均已确认Must级别。

---

## 团队评审意见分歧记录

| 评审人意见 | 团队回应 | 状态 |
|-----------|----------|------|
| 附录C不存在 | 审计狗认为评审人可能误读章节编号 | 保留原状 |
| F-18空节 | 评审人指出问题，已删除 | 已修正 |

**文档结束**
