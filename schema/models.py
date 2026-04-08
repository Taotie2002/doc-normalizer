# schema/models.py
"""Data models for doc-normalizer (SRS V10.5 §5.3)."""

from dataclasses import dataclass, field
from enum import Enum
from pathlib import Path
from typing import Any, Dict, List, Optional


class StyleType(str, Enum):
    """样式类型枚举."""
    PARAGRAPH = "paragraph"
    CHARACTER = "character"
    TABLE = "table"
    NUMBERING = "numbering"


class NumberingFormat(str, Enum):
    """编号格式枚举."""
    DECIMAL = "decimal"
    LOWER_LETTER = "lowerLetter"
    UPPER_LETTER = "upperLetter"
    LOWER_ROMAN = "lowerRoman"
    UPPER_ROMAN = "upperRoman"
    CHINESE_COUNTING = "chineseCounting"
    CHINESE_LEGAL = "chineseLegal"
    ARABIC_ALPHA = "arabicAlpha"


class PaperSize(str, Enum):
    """纸张大小枚举."""
    A4 = "A4"
    LETTER = "Letter"
    LEGAL = "Legal"
    A3 = "A3"
    A5 = "A5"


class Orientation(str, Enum):
    """页面方向枚举."""
    PORTRAIT = "portrait"
    LANDSCAPE = "landscape"


class Alignment(str, Enum):
    """对齐方式枚举."""
    LEFT = "left"
    CENTER = "center"
    RIGHT = "right"
    BOTH = "both"  # justified


# ─────────────────────────────────────────────────────────────────────────────
# StyleDef — §5.3 Full Fields
# ─────────────────────────────────────────────────────────────────────────────

@dataclass
class StyleDef:
    """样式定义 (SRS V10.5 §5.3)."""
    style_id: str                     # 样式ID
    name: str                         # 样式名称
    type: StyleType                   # paragraph | character | table | numbering
    font_name: str                    # 字体名称
    font_size_pt: float               # 字号(磅)
    bold: bool                        # 是否粗体
    italic: bool                      # 是否斜体
    underline: bool                   # 是否下划线
    color_rgb: str                    # 颜色(RGB), e.g. "FF0000"
    alignment: Alignment              # 对齐方式

    # 继承与优先级 (§5.3 全量字段)
    based_on: Optional[str] = None   # 父样式ID（如"Normal"）
    ui_priority: Optional[int] = None  # 样式排序优先级
    hidden: bool = False              # 在UI中隐藏
    quick_style: bool = False          # 快速样式栏显示
    linked_style_name: Optional[str] = None  # 链接的字符样式名
    primary_style: bool = False       # 主要样式（正文默认）

    # 段落专用属性
    line_spacing: Optional[float] = None         # 行距
    space_before_pt: Optional[float] = None       # 段前间距(磅)
    space_after_pt: Optional[float] = None        # 段后间距(磅)
    left_indent_pt: Optional[float] = None        # 左边缩进(磅)
    right_indent_pt: Optional[float] = None       # 右边缩进(磅)
    first_line_indent_pt: Optional[float] = None  # 首行缩进(磅)

    # 字符专用属性
    strike_through: bool = False      # 删除线
    double_strike_through: bool = False
    vertical_alignment: Optional[str] = None  # 上标/下标
    character_spacing_pt: Optional[float] = None  # 字符间距

    # 高级样式属性
    shading_fill: Optional[str] = None   # 底纹填充色
    border_left: Optional[Dict] = None  # 左边框
    border_right: Optional[Dict] = None
    border_top: Optional[Dict] = None
    border_bottom: Optional[Dict] = None
    border_between: Optional[Dict] = None
    border_bar: Optional[Dict] = None

    # 样式丰富度得分（§3.2 F-02）
    richness_score: float = 0.0   # 样式得分


# ─────────────────────────────────────────────────────────────────────────────
# NumberingDef — §5.3
# ─────────────────────────────────────────────────────────────────────────────

@dataclass
class LevelDef:
    """多级列表单级定义."""
    level: int                    # 级别 (0-8)
    format: NumberingFormat       # 编号格式
    start_at: int                 # 起始编号
    level_text: str = "%1."       # 级别文本格式
    alignment: Alignment = Alignment.LEFT
    indent_left_pt: Optional[float] = None
    indent_hanging_pt: Optional[float] = None
    style_link: Optional[str] = None  # 关联的样式名


@dataclass
class NumberingDef:
    """编号/多级列表定义 (SRS V10.5 §5.3 numbering.xml abstractNum)."""
    abstract_num_id: str               # 抽象编号ID
    levels: int                        # 级别数
    format: NumberingFormat            # 主格式
    start_at: int                      # 起始编号
    level_defs: List[LevelDef] = field(default_factory=list)
    name: Optional[str] = None        # 列表样式名
    style_link: Optional[str] = None   # 关联的段落样式


# ─────────────────────────────────────────────────────────────────────────────
# PageSetup — §5.3
# ─────────────────────────────────────────────────────────────────────────────

@dataclass
class PageSetup:
    """页面设置 (SRS V10.5 §5.3)."""
    paper_size: PaperSize = PaperSize.A4
    orientation: Orientation = Orientation.PORTRAIT
    top_margin_mm: float = 25.4       # 上边距(mm)
    bottom_margin_mm: float = 25.4   # 下边距(mm)
    left_margin_mm: float = 25.4     # 左边距(mm)
    right_margin_mm: float = 25.4    # 右边距(mm)
    gutter_mm: float = 0.0            # 装订线(mm)
    header_mm: float = 12.7           # 页眉距离(mm)
    footer_mm: float = 12.7           # 页脚距离(mm)

    # 分节属性 (sectPr)
    title_pg: bool = False           # titlePg: 首页不同
    pg_num_start: int = 1            # 页码起始值
    pg_num_format: str = "decimal"   # decimal | roman | alpha
    text_direction: str = "lrTb"     # 文字方向

    # 多节属性
    section_type: Optional[str] = None  # nextPage | continuous | evenPage | oddPage

    # 内部计算属性（用于 sectPr XML 输出）
    @property
    def page_width_mm(self) -> float:
        if self.paper_size == PaperSize.LETTER:
            return 215.9
        elif self.paper_size == PaperSize.LEGAL:
            return 215.9
        elif self.paper_size == PaperSize.A3:
            return 297.0
        elif self.paper_size == PaperSize.A5:
            return 148.0
        return 210.0  # A4

    @property
    def page_height_mm(self) -> float:
        if self.paper_size == PaperSize.LETTER:
            return 279.4
        elif self.paper_size == PaperSize.LEGAL:
            return 355.6
        elif self.paper_size == PaperSize.A3:
            return 420.0
        elif self.paper_size == PaperSize.A5:
            return 210.0
        return 297.0  # A4


# ─────────────────────────────────────────────────────────────────────────────
# FormatSchema — §5.3
# ─────────────────────────────────────────────────────────────────────────────

@dataclass
class FormatSchema:
    """格式描述文件完整结构 (SRS V10.5 §5.3)."""
    version: str = "1.0"                           # Schema版本
    metadata: Dict[str, Any] = field(default_factory=dict)  # 文档元信息
    styles: List[StyleDef] = field(default_factory=list)    # 样式定义列表
    numbering: List[NumberingDef] = field(default_factory=list)  # 编号定义列表
    page_setup: Optional[PageSetup] = None         # 页面设置


# ─────────────────────────────────────────────────────────────────────────────
# Result Types — §5.3
# ─────────────────────────────────────────────────────────────────────────────

@dataclass
class ApplyResult:
    """应用操作结果 (SRS V10.5 §5.3)."""
    success: bool
    modified_elements: int       # 修改的元素数量
    warnings: List[str]          # 警告信息列表
    backup_path: str             # 备份文件路径
    report_path: Path            # 报告文件路径
    error: Optional[str] = None


@dataclass
class BatchResult:
    """批量处理结果 (SRS V10.5 §5.3)."""
    total: int                           # 总文件数
    success: int                         # 成功数
    failed: int                           # 失败数
    results: List[ApplyResult] = field(default_factory=list)
    manifest_path: Optional[Path] = None  # batch_manifest.json 路径


@dataclass
class DiffReport:
    """差异分析报告 (SRS V10.5 §5.3)."""
    source_style_count: int              # 源文档样式数
    target_style_count: int              # 目标文档样式数
    differences: List[Dict] = field(default_factory=list)  # 差异列表
    warnings: List[str] = field(default_factory=list)
    scope_limitation: str = "仅针对V1支持的对象类型"
