# diff/xmldiff_analyzer.py
"""差异分析模块 (SRS V10.5 §3.9 F-19).

使用 lxml 对比源文档与格式描述的差异，生成结构化报告。

输出格式 (F-19)：
    {
        "differences": [...],
        "warnings": [...],
        "scope_limitation": "仅针对V1支持的对象类型"
    }
"""

from __future__ import annotations

import logging
import zipfile
from dataclasses import dataclass, field
from enum import Enum
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from lxml import etree

from schema.models import DiffReport, FormatSchema

logger = logging.getLogger(__name__)


# ─────────────────────────────────────────────────────────────────────────────
# 差异类型枚举
# ─────────────────────────────────────────────────────────────────────────────

class DiffType(str, Enum):
    """差异类型分类 (SRS V10.5 §3.9)."""
    STYLE_FONT = "style.font"
    STYLE_PARAGRAPH = "style.paragraph"
    STYLE_COLOR = "style.color"
    STYLE_SPACING = "style.spacing"
    NUMBERING_FORMAT = "numbering.format"
    PAGE_MARGIN = "page.margin"
    PAGE_ORIENTATION = "page.orientation"
    PAGE_SIZE = "page.size"
    SECTION_TYPE = "section.type"
    TABLE_STYLE = "table.style"
    UNKNOWN = "unknown"


class DiffSeverity(str, Enum):
    """差异严重级别 (SRS V10.5 §3.4)."""
    ERROR = "error"
    WARNING = "warning"
    INFO = "info"


# ─────────────────────────────────────────────────────────────────────────────
# 差异记录
# ─────────────────────────────────────────────────────────────────────────────

@dataclass
class DiffEntry:
    """单个差异条目."""
    diff_type: DiffType
    severity: DiffSeverity
    location: str
    source_value: Any
    target_value: Any
    message: str
    suggestion: Optional[str] = None


# ─────────────────────────────────────────────────────────────────────────────
# XMLDiffAnalyzer
# ─────────────────────────────────────────────────────────────────────────────

class XMLDiffAnalyzer:
    """OOXML 差异分析器 (SRS V10.5 §3.9 F-19).

    使用 lxml 对比 document.xml / styles.xml / numbering.xml
    中的格式差异，过滤 V1 范围外的对象 (SmartArt/图表/OLE)。

    V1 核心样式范围 (§6.2)：
        - 段落样式：Normal、Heading1-9、Title、Subtitle、Quote、List Bullet、List Number
        - 字符样式：Default Paragraph Font、Emphasis、Strong、Hyperlink
        - 表格样式：Table Normal、Table Grid
        - 页面样式：Section Properties（分节属性）
        - 编号样式：AbstractNum、Num（多级列表）
    """

    def __init__(self):
        """初始化差异分析器。"""
        self._differences: List[DiffEntry] = []
        self._warnings: List[str] = []

    def analyze(
        self,
        format_yaml: Path,
        target_docx: Path,
    ) -> DiffReport:
        """分析格式描述文件与目标文档的差异。

        Args:
            format_yaml: 格式描述文件路径 (.yaml)。
            target_docx: 目标文档路径 (.docx)。

        Returns:
            DiffReport，差异分析报告。
        """
        import yaml

        logger.info("开始差异分析: format=%s, target=%s", format_yaml, target_docx)

        self._differences = []
        self._warnings = []

        # 1. 加载格式描述文件
        with open(format_yaml, "r", encoding="utf-8") as f:
            schema_dict = yaml.safe_load(f)

        # 2. 加载目标文档 XML
        target_xmls: Dict[str, etree._Element] = {}  # type: ignore
        try:
            with zipfile.ZipFile(target_docx) as zf:
                for name in ["word/document.xml", "word/styles.xml", "word/numbering.xml"]:
                    if name in zf.namelist():
                        target_xmls[name] = etree.fromstring(zf.read(name))
        except Exception as e:
            logger.error("加载目标文档 XML 失败: %s", e)
            self._warnings.append(f"目标文档加载失败: {e}")
            return self._build_report(schema_dict, {})

        # 3. 分析各部分差异
        self._analyze_styles(schema_dict, target_xmls.get("word/styles.xml"))
        self._analyze_numbering(schema_dict, target_xmls.get("word/numbering.xml"))
        self._analyze_page_setup(schema_dict, target_xmls.get("word/document.xml"))
        self._analyze_sections(schema_dict, target_xmls.get("word/document.xml"))

        # 4. 检查 V1 范围外对象
        self._check_v1_scope_limitation(target_xmls.get("word/document.xml"))

        logger.info(
            "差异分析完成: 发现 %d 个差异，%d 个警告",
            len(self._differences),
            len(self._warnings),
        )

        return self._build_report(schema_dict, target_xmls)

    def _analyze_styles(
        self,
        schema_dict: Dict[str, Any],
        styles_xml: Optional[etree._Element],  # type: ignore
    ) -> None:
        """分析样式差异。"""
        if styles_xml is None:
            self._warnings.append("styles.xml 不存在，跳过样式差异分析")
            return

        W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
        schema_styles = schema_dict.get("styles", [])

        target_style_map: Dict[str, etree._Element] = {}  # type: ignore
        for style_el in styles_xml.findall(f".//{W}style"):
            name_el = style_el.find(f"{W}name")
            if name_el is not None:
                name = name_el.get(f"{W}val") or ""
                target_style_map[name] = style_el

        for schema_style in schema_styles:
            name = schema_style.get("name", "")
            target_style = target_style_map.get(name)

            if target_style is None:
                self._differences.append(
                    DiffEntry(
                        diff_type=DiffType.UNKNOWN,
                        severity=DiffSeverity.WARNING,
                        location=f"styles.xml/{name}",
                        source_value=schema_style,
                        target_value=None,
                        message=f"目标文档中缺少样式 '{name}'",
                        suggestion=f"应用格式描述文件中的 '{name}' 定义",
                    )
                )
                continue

            self._compare_font_props(schema_style, target_style, name)
            self._compare_paragraph_props(schema_style, target_style, name)

    def _compare_font_props(
        self,
        schema_style: Dict[str, Any],
        target_el: etree._Element,  # type: ignore
        style_name: str,
    ) -> None:
        """对比字符属性差异."""
        W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

        schema_font = schema_style.get("font_name", "宋体")
        schema_size = schema_style.get("font_size_pt", 10.5)
        schema_color = schema_style.get("color_rgb", "000000")

        rpr = target_el.find(f".//{W}rPr")
        if rpr is None:
            self._differences.append(
                DiffEntry(
                    diff_type=DiffType.STYLE_FONT,
                    severity=DiffSeverity.WARNING,
                    location=f"styles.xml/{style_name}/rPr",
                    source_value=f"font={schema_font}, size={schema_size}",
                    target_value="(无 rPr)",
                    message=f"样式 '{style_name}' 缺少字符属性定义",
                )
            )
            return

        # 字体
        rfonts = rpr.find(f"{W}rFonts")
        target_font = "宋体"
        if rfonts is not None:
            for attr in [f"{W}ascii", f"{W}hAnsi", f"{W}eastAsia"]:
                val = rfonts.get(attr)
                if val:
                    target_font = val
                    break

        if schema_font.lower() != target_font.lower():
            self._differences.append(
                DiffEntry(
                    diff_type=DiffType.STYLE_FONT,
                    severity=DiffSeverity.INFO,
                    location=f"styles.xml/{style_name}/rFonts",
                    source_value=schema_font,
                    target_value=target_font,
                    message=f"字体差异: '{schema_font}' vs '{target_font}'",
                )
            )

        # 字号
        sz = rpr.find(f"{W}sz")
        target_size = 10.5
        if sz is not None:
            val = sz.get(f"{W}val")
            if val:
                target_size = float(val) / 2.0

        if abs(schema_size - target_size) > 0.1:
            self._differences.append(
                DiffEntry(
                    diff_type=DiffType.STYLE_FONT,
                    severity=DiffSeverity.INFO,
                    location=f"styles.xml/{style_name}/sz",
                    source_value=f"{schema_size}pt",
                    target_value=f"{target_size}pt",
                    message=f"字号差异: {schema_size}pt vs {target_size}pt",
                )
            )

        # 颜色
        color_el = rpr.find(f"{W}color")
        target_color = "000000"
        if color_el is not None:
            target_color = color_el.get(f"{W}val") or "000000"

        if schema_color.lower() != target_color.lower():
            self._differences.append(
                DiffEntry(
                    diff_type=DiffType.STYLE_COLOR,
                    severity=DiffSeverity.INFO,
                    location=f"styles.xml/{style_name}/color",
                    source_value=f"#{schema_color}",
                    target_value=f"#{target_color}",
                    message=f"颜色差异: #{schema_color} vs #{target_color}",
                )
            )

    def _compare_paragraph_props(
        self,
        schema_style: Dict[str, Any],
        target_el: etree._Element,  # type: ignore
        style_name: str,
    ) -> None:
        """对比段落属性差异."""
        W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

        schema_align = schema_style.get("alignment", "left")
        schema_space_before = schema_style.get("space_before_pt")
        schema_space_after = schema_style.get("space_after_pt")
        schema_line_spacing = schema_style.get("line_spacing")

        ppr = target_el.find(f".//{W}pPr")
        if ppr is None:
            return

        # 对齐
        jc = ppr.find(f"{W}jc")
        target_align = "left"
        if jc is not None:
            target_align = jc.get(f"{W}val") or "left"

        if schema_align != target_align:
            self._differences.append(
                DiffEntry(
                    diff_type=DiffType.STYLE_PARAGRAPH,
                    severity=DiffSeverity.INFO,
                    location=f"styles.xml/{style_name}/jc",
                    source_value=schema_align,
                    target_value=target_align,
                    message=f"对齐方式差异: {schema_align} vs {target_align}",
                )
            )

        # 间距
        spacing = ppr.find(f"{W}spacing")
        if spacing is not None:
            target_before = spacing.get(f"{W}before")
            target_after = spacing.get(f"{W}after")

            if schema_space_before is not None:
                target_before_pt = float(target_before or "0") / 20.0
                if abs(schema_space_before - target_before_pt) > 0.5:
                    self._differences.append(
                        DiffEntry(
                            diff_type=DiffType.STYLE_SPACING,
                            severity=DiffSeverity.INFO,
                            location=f"styles.xml/{style_name}/spacing.before",
                            source_value=f"{schema_space_before}pt",
                            target_value=f"{target_before_pt}pt",
                            message="段前间距差异",
                        )
                    )

            if schema_space_after is not None:
                target_after_pt = float(target_after or "0") / 20.0
                if abs(schema_space_after - target_after_pt) > 0.5:
                    self._differences.append(
                        DiffEntry(
                            diff_type=DiffType.STYLE_SPACING,
                            severity=DiffSeverity.INFO,
                            location=f"styles.xml/{style_name}/spacing.after",
                            source_value=f"{schema_space_after}pt",
                            target_value=f"{target_after_pt}pt",
                            message="段后间距差异",
                        )
                    )

    def _analyze_numbering(
        self,
        schema_dict: Dict[str, Any],
        numbering_xml: Optional[etree._Element],  # type: ignore
    ) -> None:
        """分析多级列表/编号差异."""
        if numbering_xml is None:
            self._warnings.append("numbering.xml 不存在，跳过编号差异分析")
            return

        W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
        schema_numbering = schema_dict.get("numbering", [])

        for schema_num in schema_numbering:
            abstract_id = schema_num.get("abstract_num_id", "0")
            existing = numbering_xml.find(
                f".//{W}abstractNum[@{W}abstractNumId='{abstract_id}']"
            )

            if existing is None:
                self._differences.append(
                    DiffEntry(
                        diff_type=DiffType.NUMBERING_FORMAT,
                        severity=DiffSeverity.WARNING,
                        location=f"numbering.xml/abstractNum[@id={abstract_id}]",
                        source_value=schema_num,
                        target_value=None,
                        message=f"目标文档缺少编号定义 {abstract_id}",
                    )
                )

    def _analyze_page_setup(
        self,
        schema_dict: Dict[str, Any],
        document_xml: Optional[etree._Element],  # type: ignore
    ) -> None:
        """分析页面设置差异 (sectPr → pgSz / pgMar)."""
        if document_xml is None:
            return

        W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
        page_setup = schema_dict.get("page_setup", {})

        if not page_setup:
            return

        sect_prs = document_xml.findall(f".//{W}sectPr")
        if not sect_prs:
            return

        sect_pr = sect_prs[-1]

        # 纸张大小
        pg_sz = sect_pr.find(f"{W}pgSz")
        if pg_sz is not None:
            w_twips = pg_sz.get(f"{W}w")
            h_twips = pg_sz.get(f"{W}h")

            if w_twips and h_twips:
                target_width_mm = float(w_twips) / 567.0
                target_height_mm = float(h_twips) / 567.0

                schema_width = page_setup.get("page_width_mm", 210.0)
                schema_height = page_setup.get("page_height_mm", 297.0)

                if abs(target_width_mm - schema_width) > 0.5:
                    self._differences.append(
                        DiffEntry(
                            diff_type=DiffType.PAGE_SIZE,
                            severity=DiffSeverity.WARNING,
                            location="sectPr/pgSz",
                            source_value=f"{schema_width}mm",
                            target_value=f"{target_width_mm}mm",
                            message="纸张宽度差异",
                        )
                    )

        # 页边距
        pg_mar = sect_pr.find(f"{W}pgMar")
        if pg_mar is not None:
            schema_margin_keys = [
                ("top_margin_mm", f"{W}top"),
                ("bottom_margin_mm", f"{W}bottom"),
                ("left_margin_mm", f"{W}left"),
                ("right_margin_mm", f"{W}right"),
            ]

            for schema_key, xml_attr in schema_margin_keys:
                schema_val = page_setup.get(schema_key)
                if schema_val is None:
                    continue

                target_twips = pg_mar.get(xml_attr)
                if target_twips:
                    target_mm = float(target_twips) / 567.0
                    if abs(schema_val - target_mm) > 0.5:
                        self._differences.append(
                            DiffEntry(
                                diff_type=DiffType.PAGE_MARGIN,
                                severity=DiffSeverity.WARNING,
                                location=f"sectPr/pgMar/{xml_attr}",
                                source_value=f"{schema_val}mm",
                                target_value=f"{target_mm}mm",
                                message=f"{schema_key}差异",
                            )
                        )

    def _analyze_sections(
        self,
        schema_dict: Dict[str, Any],
        document_xml: Optional[etree._Element],  # type: ignore
    ) -> None:
        """分析分节属性差异 (sectPr/sectionType)."""
        if document_xml is None:
            return

        W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
        sect_prs = document_xml.findall(f".//{W}sectPr")

        for i, sect_pr in enumerate(sect_prs):
            sect_type = sect_pr.find(f"{W}type")
            if sect_type is not None:
                target_type = sect_type.get(f"{W}val")
                schema_sect_type = schema_dict.get("page_setup", {}).get("section_type")

                if schema_sect_type and target_type != schema_sect_type:
                    self._differences.append(
                        DiffEntry(
                            diff_type=DiffType.SECTION_TYPE,
                            severity=DiffSeverity.INFO,
                            location=f"sectPr[{i}]/type",
                            source_value=schema_sect_type,
                            target_value=target_type,
                            message=f"分节符类型差异: {schema_sect_type} vs {target_type}",
                        )
                    )

    def _check_v1_scope_limitation(
        self,
        document_xml: Optional[etree._Element],  # type: ignore
    ) -> None:
        """检查 V1 范围外对象的存在 (SmartArt/图表/OLE)."""
        if document_xml is None:
            return

        W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

        # 检查 SmartArt
        if document_xml.find(f".//{W}sp") is not None:
            self._warnings.append(
                "scope_limitation: 文档包含 SmartArt/图形对象，"
                "V1 仅保留布局，字体样式可能受影响"
            )

        # 检查图表
        if document_xml.find(f".//{W}chart") is not None:
            self._warnings.append(
                "scope_limitation: 文档包含图表 (Chart)，"
                "V1 仅保留数据源引用，图表样式V2支持"
            )

        # 检查 OLE
        ole_objects = document_xml.findall(f".//{W}object")
        if ole_objects:
            self._warnings.append(
                "scope_limitation: 文档包含 OLE 嵌入对象，"
                "V1 仅记录不处理内容"
            )

    def _build_report(
        self,
        schema_dict: Dict[str, Any],
        target_xmls: Dict[str, etree._Element],  # type: ignore
    ) -> DiffReport:
        """构建最终差异报告。"""
        target_style_count = 0
        if "word/styles.xml" in target_xmls:
            W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
            target_style_count = len(
                target_xmls["word/styles.xml"].findall(f".//{W}style")
            )

        return DiffReport(
            source_style_count=len(schema_dict.get("styles", [])),
            target_style_count=target_style_count,
            differences=[
                {
                    "type": d.diff_type.value,
                    "severity": d.severity.value,
                    "location": d.location,
                    "source": d.source_value,
                    "target": d.target_value,
                    "message": d.message,
                    "suggestion": d.suggestion,
                }
                for d in self._differences
            ],
            warnings=self._warnings,
            scope_limitation="仅针对V1支持的对象类型",
        )


# ─────────────────────────────────────────────────────────────────────────────
# 顶层函数 (§5.4)
# ─────────────────────────────────────────────────────────────────────────────

def diff_analysis(
    format_yaml: Path,
    target_docx: Path,
) -> DiffReport:
    """生成差异分析报告 (SRS V10.5 §5.4 F-19 / §3.9).

    Args:
        format_yaml: 格式描述文件路径 (.yaml)。
        target_docx: 目标文档路径 (.docx)。

    Returns:
        DiffReport。
    """
    analyzer = XMLDiffAnalyzer()
    return analyzer.analyze(format_yaml, target_docx)


def export_html_report(report: DiffReport, output_html: Path) -> None:
    """将差异报告导出为 HTML 格式 (V2 可视化报告).

    Args:
        report: DiffReport。
        output_html: 输出 HTML 文件路径。
    """
    from datetime import datetime

    html = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<title>格式差异分析报告</title>
<style>
body {{ font-family: "Microsoft YaHei", Arial, sans-serif; margin: 40px; }}
h1 {{ color: #333; }}
.warnings {{ background: #fff3cd; padding: 10px; border-radius: 4px; }}
.diff {{ margin: 10px 0; padding: 10px; border-left: 4px solid #ccc; }}
.diff.error {{ border-color: #dc3545; background: #f8d7da; }}
.diff.warning {{ border-color: #ffc107; background: #fff3cd; }}
.diff.info {{ border-color: #17a2b8; background: #d1ecf1; }}
.scope {{ color: #666; font-style: italic; margin-top: 20px; }}
table {{ border-collapse: collapse; width: 100%; }}
th, td {{ border: 1px solid #ddd; padding: 8px; text-align: left; }}
th {{ background: #f4f4f4; }}
</style>
</head>
<body>
<h1>📋 格式差异分析报告</h1>
<p>生成时间: {datetime.now().strftime("%Y-%m-%d %H:%M:%S")}</p>
<p>样式数: 源={report.source_style_count}, 目标={report.target_style_count}</p>

<h2>⚠️ 警告 / 范围限制</h2>
<div class="warnings">
{chr(10).join(f"<p>{w}</p>" for w in report.warnings) if report.warnings else "<p>无</p>"}
</div>

<h2>📊 差异详情</h2>
<table>
<tr>
  <th>严重级别</th>
  <th>类型</th>
  <th>位置</th>
  <th>源值</th>
  <th>目标值</th>
  <th>说明</th>
</tr>
"""

    for d in report.differences:
        html += f"""<tr>
  <td><span class="diff {d['severity']}">{d['severity'].upper()}</span></td>
  <td>{d['type']}</td>
  <td><code>{d['location']}</code></td>
  <td>{d['source']}</td>
  <td>{d['target']}</td>
  <td>{d['message']}</td>
</tr>
"""

    html += f"""
</table>
<p class="scope">⚠️ {report.scope_limitation}</p>
</body>
</html>
"""

    with open(output_html, "w", encoding="utf-8") as f:
        f.write(html)

    logger.info("HTML 报告已导出: %s", output_html)
