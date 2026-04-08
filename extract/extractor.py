# extract/extractor.py
"""格式抽取模块 (SRS V10.5 §3.1 F-01).

从标准文档中提取全部格式特征，使用 lxml 直接解析底层 OOXML 结构。

技术策略 (§5.1)：
    - 简单段落操作用 python-docx。
    - 高级样式（继承）、多级列表 (abstractNum)、分节属性 (sectPr) 使用 lxml XPath。
"""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
from typing import (
    Any,
    Dict,
    List,
    Optional,
)
from xml.etree import ElementTree as ET

import zipfile
from lxml import etree

from schema.models import (
    Alignment,
    FormatSchema,
    NumberingDef,
    NumberingFormat,
    PageSetup,
    PaperSize,
    LevelDef,
    Orientation,
    StyleDef,
    StyleType,
)


# OOXML 命名空间 (ECMA-376)
NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
}

# 注册命名空间以支持 XPath
for prefix, uri in NS.items():
    ET.register_namespace(prefix, uri)

W = f"{{{NS['w']}}}"


# ─────────────────────────────────────────────────────────────────────────────
# StyleDef 扩展（lxml 专用字段）
# ─────────────────────────────────────────────────────────────────────────────

@dataclass
class StyleDefExtracted:
    """从 document 实际抽取的样式（含 lxml 底层字段）."""
    style_id: str
    name: str
    type: str  # paragraph | character | table | numbering

    # 字体属性
    font_name: str = "宋体"
    font_size_pt: float = 10.5
    bold: bool = False
    italic: bool = False
    underline: bool = False
    color_rgb: str = "000000"

    # 段落属性
    alignment: str = "left"
    line_spacing: Optional[float] = None
    space_before_pt: Optional[float] = None
    space_after_pt: Optional[float] = None
    left_indent_pt: Optional[float] = None
    right_indent_pt: Optional[float] = None
    first_line_indent_pt: Optional[float] = None

    # 样式继承 (§5.3 based_on)
    based_on: Optional[str] = None
    ui_priority: Optional[int] = None
    hidden: bool = False
    quick_style: bool = False
    primary_style: bool = False

    # lxml 原始 XML 节点
    _raw_wtl: Optional[etree._Element] = None  # type: ignore


# ─────────────────────────────────────────────────────────────────────────────
# NumberingDef 扩展
# ─────────────────────────────────────────────────────────────────────────────

@dataclass
class LevelDefExtracted:
    """多级列表单级定义 (从 numbering.xml 抽取)."""
    level: int
    format: str
    start_at: int
    level_text: str = "%1."
    alignment: str = "left"
    indent_left_pt: Optional[float] = None
    indent_hanging_pt: Optional[float] = None
    style_link: Optional[str] = None


@dataclass
class NumberingDefExtracted:
    """多级列表定义 (从 numbering.xml abstractNum 抽取)."""
    abstract_num_id: str
    levels: int
    format: str
    start_at: int
    level_defs: List[LevelDefExtracted] = field(default_factory=list)
    name: Optional[str] = None
    style_link: Optional[str] = None


# ─────────────────────────────────────────────────────────────────────────────
# ExtractFormat — 格式抽取器
# ─────────────────────────────────────────────────────────────────────────────

class ExtractFormat:
    """格式抽取器 (SRS V10.5 F-01).

    从标准 .docx 文档中提取完整格式特征，生成 FormatSchema。

    解析内容：
        - document.xml（正文内容树）
        - styles.xml（全部样式定义）
        - numbering.xml（编号列表定义）
        - settings.xml（文档设置）
        - sectPr（分节属性）
    """

    # 抽取模式 (F-03)
    MODE_MINIMAL = "minimal"
    MODE_STANDARD = "standard"
    MODE_FULL = "full"

    def __init__(self):
        """初始化抽取器。"""
        self._docx_path: Optional[Path] = None
        self._styles_xml: Optional[etree._Element] = None  # type: ignore
        self._numbering_xml: Optional[etree._Element] = None  # type: ignore
        self._document_xml: Optional[etree._Element] = None  # type: ignore
        self._settings_xml: Optional[etree._Element] = None  # type: ignore
        self._rels: Dict[str, str] = {}

    def extract(self, input_docx: Path, mode: str = "standard") -> FormatSchema:
        """从标准文档抽取格式特征。

        Args:
            input_docx: 标准文档路径 (.docx)。
            mode: 抽取模式 (minimal | standard | full)。

        Returns:
            FormatSchema，格式描述文件对象。

        Raises:
            FileNotFoundError: 文件不存在。
            zipfile.BadZipFile: ZIP 包损坏。
            XMLStructureError: XML 解析失败。
        """
        from schema.exceptions import XMLStructureError

        self._docx_path = input_docx

        # 加载所有 XML 树
        self._load_xml_trees(input_docx)

        # 抽取各部分
        styles = self._extract_styles()
        numbering = self._extract_numbering() if mode != self.MODE_MINIMAL else []
        page_setup = self._extract_page_setup()
        metadata = self._extract_metadata()

        return FormatSchema(
            version="1.0",
            metadata=metadata,
            styles=styles,
            numbering=numbering,
            page_setup=page_setup,
        )

    # ─────────────────────────────────────────────────────────────────────────
    # 私有方法：加载 XML 树
    # ─────────────────────────────────────────────────────────────────────────

    def _load_xml_trees(self, docx_path: Path) -> None:
        """从 docx ZIP 包加载各 XML 树。"""
        from schema.exceptions import XMLStructureError

        try:
            with zipfile.ZipFile(docx_path) as zf:
                if "word/styles.xml" in zf.namelist():
                    self._styles_xml = self._parse_xml(zf.read("word/styles.xml"))

                if "word/numbering.xml" in zf.namelist():
                    self._numbering_xml = self._parse_xml(zf.read("word/numbering.xml"))

                self._document_xml = self._parse_xml(zf.read("word/document.xml"))

                if "word/settings.xml" in zf.namelist():
                    self._settings_xml = self._parse_xml(zf.read("word/settings.xml"))

                self._rels = self._load_rels(zf)

        except zipfile.BadZipFile as e:
            raise XMLStructureError(f"DOCX ZIP 包损坏: {e}") from e
        except KeyError as e:
            raise XMLStructureError(f"DOCX 内部结构缺失: {e}") from e

    @staticmethod
    def _parse_xml(raw: bytes) -> etree._Element:  # type: ignore
        """解析原始 XML 字节流为 lxml Element。

        安全加固 (§4.4)：
            - 禁用外部实体 (resolve_entities=False)。
        """
        parser = etree.XMLParser(resolve_entities=False)
        root = etree.fromstring(raw, parser=parser)
        return root

    @staticmethod
    def _load_rels(zf: zipfile.ZipFile) -> Dict[str, str]:
        """加载 .rels 关系文件，构建 rId → target 映射。"""
        rels: Dict[str, str] = {}
        for name in zf.namelist():
            if name.startswith("word/_rels/") and name.endswith(".rels"):
                tree = etree.fromstring(zf.read(name))
                for rel in tree:
                    rid = rel.get("Id")
                    target = rel.get("Target")
                    if rid and target:
                        rels[rid] = target
        return rels

    # ─────────────────────────────────────────────────────────────────────────
    # 私有方法：抽取各部分
    # ─────────────────────────────────────────────────────────────────────────

    def _extract_styles(self) -> List[StyleDef]:
        """从 styles.xml 抽取全部样式定义。

        策略 (§5.1)：
            - 基础属性用 python-docx Style 对象。
            - 高级属性（based_on 继承链、边框、底纹）用 lxml XPath 直接读取 w:style。
        """
        if self._styles_xml is None:
            return []

        style_nodes = self._styles_xml.findall(f".//{W}style")
        styles: List[StyleDef] = []

        for node in style_nodes:
            style = self._parse_style_node(node)
            if style:
                styles.append(style)

        return styles

    def _parse_style_node(self, node: etree._Element) -> Optional[StyleDef]:  # type: ignore
        """解析单个 w:style 节点为 StyleDef。"""
        style_id = node.get(f"{W}styleId") or ""
        style_type = node.get(f"{W}type") or "paragraph"
        name_el = node.find(f"{W}name")
        name = name_el.get(f"{W}val") if name_el is not None else style_id

        font_name = self._get_font_name(node)
        font_size_pt = self._get_font_size(node)
        bold = self._get_run_prop_bool(node, "b")
        italic = self._get_run_prop_bool(node, "i")
        underline = self._get_run_prop_bool(node, "u")
        color_rgb = self._get_color(node)
        alignment = self._get_alignment(node)

        # §5.3 全量字段：based_on
        based_on_el = node.find(f"{W}basedOn")
        based_on = based_on_el.get(f"{W}val") if based_on_el is not None else None

        # uiPriority
        ui_priority_el = node.find(f"{W}uiPriority")
        ui_priority = None
        if ui_priority_el is not None:
            try:
                ui_priority = int(ui_priority_el.get(f"{W}val") or "0")
            except ValueError:
                ui_priority = None

        # hidden / quickStyle
        hidden = node.get(f"{W}hidden") == "1"
        quick_style = node.get(f"{W}quickStyle") == "1"

        try:
            return StyleDef(
                style_id=style_id,
                name=name,
                type=StyleType(style_type),
                font_name=font_name,
                font_size_pt=font_size_pt,
                bold=bold,
                italic=italic,
                underline=underline,
                color_rgb=color_rgb,
                alignment=Alignment(alignment),
                based_on=based_on,
                ui_priority=ui_priority,
                hidden=hidden,
                quick_style=quick_style,
            )
        except ValueError:
            return None

    def _get_font_name(self, node: etree._Element) -> str:  # type: ignore
        """从 w:rPr（字符属性）中提取字体名称。"""
        rpr = node.find(f".//{W}rPr")
        if rpr is None:
            return "宋体"

        rfonts = rpr.find(f"{W}rFonts")
        if rfonts is not None:
            for attr in [f"{W}ascii", f"{W}hAnsi", f"{W}eastAsia"]:
                val = rfonts.get(attr)
                if val:
                    return val
        return "宋体"

    def _get_font_size(self, node: etree._Element) -> float:
        """从 w:rPr 提取字号（单位：半磅，转为磅）。"""
        rpr = node.find(f".//{W}rPr")
        if rpr is None:
            return 10.5

        sz = rpr.find(f"{W}sz")
        if sz is not None:
            val = sz.get(f"{W}val")
            if val:
                return float(val) / 2.0
        return 10.5

    @staticmethod
    def _get_run_prop_bool(node: etree._Element, prop: str) -> bool:  # type: ignore
        """检查 w:rPr 中指定属性是否存在。"""
        rpr = node.find(f".//{W}rPr")
        if rpr is None:
            return False
        return rpr.find(f"{W}{prop}") is not None

    @staticmethod
    def _get_color(node: etree._Element) -> str:  # type: ignore
        """从 w:rPr 提取颜色 (RGB)。"""
        rpr = node.find(f".//{W}rPr")
        if rpr is None:
            return "000000"

        color = rpr.find(f"{W}color")
        if color is not None:
            return color.get(f"{W}val") or "000000"
        return "000000"

    @staticmethod
    def _get_alignment(node: etree._Element) -> str:  # type: ignore
        """从 w:pPr 提取对齐方式。"""
        ppr = node.find(f".//{W}pPr")
        if ppr is None:
            return "left"

        jc = ppr.find(f"{W}jc")
        if jc is not None:
            return jc.get(f"{W}val") or "left"
        return "left"

    def _extract_numbering(self) -> List[NumberingDef]:
        """从 numbering.xml 抽取多级列表定义 (abstractNum)。"""
        if self._numbering_xml is None:
            return []

        numbering: List[NumberingDef] = []
        abstract_nums = self._numbering_xml.findall(f".//{W}abstractNum")

        for an in abstract_nums:
            abstract_id = an.get(f"{W}abstractNumId") or "0"
            levels = len(an.findall(f"{W}lvl"))

            first_lvl = an.find(f"{W}lvl")
            format_str = "decimal"
            start_at = 1

            if first_lvl is not None:
                num_fmt = first_lvl.find(f"{W}numFmt")
                if num_fmt is not None:
                    format_str = num_fmt.get(f"{W}val") or "decimal"
                start_val = first_lvl.find(f"{W}start")
                if start_val is not None:
                    start_at = int(start_val.get(f"{W}val") or "1")

            level_defs: List[LevelDef] = []
            for lvl_node in an.findall(f"{W}lvl"):
                lvl = int(lvl_node.get(f"{W}ilvl") or "0")
                lvl_fmt = lvl_node.find(f"{W}numFmt")
                lvl_format = lvl_fmt.get(f"{W}val") if lvl_fmt is not None else "decimal"

                lvl_start = lvl_node.find(f"{W}start")
                lvl_start_val = int(lvl_start.get(f"{W}val")) if lvl_start is not None else 1

                lvl_text = lvl_node.find(f"{W}lvlText")
                lvl_text_val = lvl_text.get(f"{W}val") if lvl_text is not None else f"%{lvl + 1}."

                lvl_jc = lvl_node.find(f"{W}jc")
                lvl_alignment = lvl_jc.get(f"{W}val") if lvl_jc is not None else "left"

                level_defs.append(LevelDef(
                    level=lvl,
                    format=NumberingFormat(lvl_format),
                    start_at=lvl_start_val,
                    level_text=lvl_text_val,
                    alignment=Alignment(lvl_alignment),
                ))

            try:
                numbering.append(NumberingDef(
                    abstract_num_id=abstract_id,
                    levels=levels,
                    format=NumberingFormat(format_str),
                    start_at=start_at,
                    level_defs=level_defs,
                ))
            except ValueError:
                continue

        return numbering

    def _extract_page_setup(self) -> PageSetup:
        """从 sectPr 抽取页面设置和分节属性。"""
        if self._document_xml is None:
            return PageSetup()

        sect_prs = self._document_xml.findall(f".//{W}sectPr")
        if not sect_prs:
            return PageSetup()

        sect_pr = sect_prs[-1] if sect_prs else None
        if sect_pr is None:
            return PageSetup()

        # 纸张大小
        pg_sz = sect_pr.find(f"{W}pgSz")
        paper_size = PaperSize.A4
        orientation = Orientation.PORTRAIT
        page_width_mm = 210.0
        page_height_mm = 297.0

        if pg_sz is not None:
            w_val = pg_sz.get(f"{W}w")
            h_val = pg_sz.get(f"{W}h")
            orient = pg_sz.get(f"{W}orient")

            if w_val and h_val:
                page_width_mm = float(w_val) / 567.0
                page_height_mm = float(h_val) / 567.0

                if orient == "landscape" or page_width_mm > page_height_mm:
                    orientation = Orientation.LANDSCAPE

        # 页边距
        pg_mar = sect_pr.find(f"{W}pgMar")
        top = bottom = left = right = gutter = 25.4

        if pg_mar is not None:
            top = float(pg_mar.get(f"{W}top", "1440")) / 567.0
            bottom = float(pg_mar.get(f"{W}bottom", "1440")) / 567.0
            left = float(pg_mar.get(f"{W}left", "1440")) / 567.0
            right = float(pg_mar.get(f"{W}right", "1440")) / 567.0
            gutter = float(pg_mar.get(f"{W}gutter", "0")) / 567.0

        # titlePg（首页不同）
        title_pg_el = sect_pr.find(f"{W}titlePg")
        title_pg = title_pg_el is not None and title_pg_el.get(f"{W}val") == "1"

        # 页码格式
        pg_num_type = sect_pr.find(f"{W}pgNumType")
        pg_num_format = "decimal"
        pg_num_start = 1

        if pg_num_type is not None:
            pg_num_format = pg_num_type.get(f"{W}fmt") or "decimal"
            start_val = pg_num_type.get(f"{W}start")
            if start_val:
                pg_num_start = int(start_val)

        return PageSetup(
            paper_size=paper_size,
            orientation=orientation,
            top_margin_mm=top,
            bottom_margin_mm=bottom,
            left_margin_mm=left,
            right_margin_mm=right,
            gutter_mm=gutter,
            title_pg=title_pg,
            pg_num_start=pg_num_start,
            pg_num_format=pg_num_format,
        )

    def _extract_metadata(self) -> Dict[str, Any]:
        """提取文档元数据。

        安全加固 (§4.4)：
            - 抽取时去除作者/公司敏感信息。
        """
        metadata: Dict[str, Any] = {}

        if self._docx_path is None:
            return metadata

        try:
            with zipfile.ZipFile(self._docx_path) as zf:
                if "docProps/core.xml" in zf.namelist():
                    core = etree.fromstring(zf.read("docProps/core.xml"))
                    dc = "http://purl.org/dc/elements/1.1/"

                    created = core.find(f"{{{dc}}}created")
                    if created is not None and created.text:
                        metadata["created"] = created.text

                    modified = core.find(f"{{{dc}}}modified")
                    if modified is not None and modified.text:
                        metadata["modified"] = modified.text

                    # 不保留作者/公司（敏感信息，§4.4）

        except Exception:
            pass

        return metadata


# ─────────────────────────────────────────────────────────────────────────────
# extract_format — 顶层函数 (§5.4)
# ─────────────────────────────────────────────────────────────────────────────

def extract_format(input_docx: Path, mode: str = "standard") -> FormatSchema:
    """从标准文档抽取格式 (SRS V10.5 §5.4 F-01).

    Args:
        input_docx: 标准 .docx 文档路径。
        mode: 抽取模式 (minimal | standard | full)，默认 standard。

    Returns:
        FormatSchema，格式描述文件对象。

    Raises:
        FileNotFoundError: 文件不存在。
        zipfile.BadZipFile: DOCX 包损坏。
        XMLStructureError: XML 解析失败。
    """
    extractor = ExtractFormat()
    return extractor.extract(input_docx, mode=mode)
