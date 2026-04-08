# tests/test_style_diff_assertion.py
"""V-03 样式覆盖差异率断言 (SRS V10.5 §7.1 / §5.7).

差异率公式 (§7.1 V-03 注)：
    差异 < w:p>数/总<w:p>数
"""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import pytest
from lxml import etree

from schema.models import FormatSchema


W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


@dataclass
class StyleDiffResult:
    """单个段落的样式差异结果."""
    paragraph_index: int
    xpath: str
    expected_style: str
    actual_style: str
    is_match: bool
    diff_attributes: Dict[str, Tuple[Any, Any]]


@dataclass
class StyleDiffReport:
    """V-03 样式差异率报告."""
    total_paragraphs: int
    matched_paragraphs: int
    mismatched_paragraphs: int
    difference_rate: float
    diff_details: List[StyleDiffResult]
    scope_exclusions: List[str]
    pass_v03: bool


class StyleDiffAssertionError(AssertionError):
    """V-03 差异率断言失败异常."""

    def __init__(self, report: StyleDiffReport, message: str = ""):
        self.report = report
        detail = (
            f"V-03 样式差异率超标: {report.difference_rate:.2%} "
            f"(阈值 < 1%), 不一致段落 {report.mismatched_paragraphs}/{report.total_paragraphs}\n"
            f"详情: {[d.xpath for d in report.diff_details]}"
        )
        super().__init__(detail if not message else f"{message}\n{detail}")


def compute_v03_diff_rate(
    document_xml_path: Path,
    format_schema: FormatSchema,
    excluded_docx_path: Optional[Path] = None,
) -> StyleDiffReport:
    """计算 V-03 样式覆盖差异率。"""
    if str(document_xml_path).endswith(".docx"):
        import zipfile
        with zipfile.ZipFile(document_xml_path) as zf:
            doc_bytes = zf.read("word/document.xml")
    else:
        doc_bytes = Path(document_xml_path).read_bytes()

    tree = etree.fromstring(doc_bytes)
    all_paragraphs = tree.findall(f".//{W}p")

    if not all_paragraphs:
        return StyleDiffReport(
            total_paragraphs=0,
            matched_paragraphs=0,
            mismatched_paragraphs=0,
            difference_rate=0.0,
            diff_details=[],
            scope_exclusions=[],
            pass_v03=True,
        )

    style_map: Dict[str, Any] = {s.name: s for s in format_schema.styles}
    diff_details: List[StyleDiffResult] = []
    matched = 0
    mismatched = 0

    for idx, p_el in enumerate(all_paragraphs):
        pPr = p_el.find(f"{W}pPr")
        style_id = None
        if pPr is not None:
            pStyle = pPr.find(f"{W}pStyle")
            if pStyle is not None:
                style_id = pStyle.get(f"{W}val")

        expected_style_def = None
        for s in format_schema.styles:
            if s.style_id == style_id or s.name.lower() == style_id.lower():
                expected_style_def = s
                break

        if expected_style_def is None:
            diff_details.append(
                StyleDiffResult(
                    paragraph_index=idx,
                    xpath=f"//w:body/w:p[{idx + 1}]",
                    expected_style="(样式不存在于格式描述)",
                    actual_style=style_id or "(无样式)",
                    is_match=False,
                    diff_attributes={},
                )
            )
            mismatched += 1
            continue

        diff_attrs: Dict[str, Tuple[Any, Any]] = {}

        actual_font = _extract_font_from_p(p_el)
        if actual_font and actual_font.lower() != expected_style_def.font_name.lower():
            diff_attrs["font_name"] = (expected_style_def.font_name, actual_font)

        actual_size = _extract_font_size_from_p(p_el)
        if actual_size is not None and abs(actual_size - expected_style_def.font_size_pt) > 0.1:
            diff_attrs["font_size_pt"] = (expected_style_def.font_size_pt, actual_size)

        actual_align = _extract_alignment_from_p(p_el)
        if actual_align and actual_align != expected_style_def.alignment.value:
            diff_attrs["alignment"] = (expected_style_def.alignment.value, actual_align)

        actual_bold = _extract_bold_from_p(p_el)
        if actual_bold != expected_style_def.bold:
            diff_attrs["bold"] = (expected_style_def.bold, actual_bold)

        if diff_attrs:
            diff_details.append(
                StyleDiffResult(
                    paragraph_index=idx,
                    xpath=f"//w:body/w:p[{idx + 1}]",
                    expected_style=expected_style_def.name,
                    actual_style=style_id or "(无)",
                    is_match=False,
                    diff_attributes=diff_attrs,
                )
            )
            mismatched += 1
        else:
            matched += 1

    difference_rate = mismatched / len(all_paragraphs) if all_paragraphs else 0.0
    exclusions = _detect_v1_exclusions(excluded_docx_path or document_xml_path)
    scope_neutral = bool(exclusions)
    pass_v03 = True if scope_neutral else difference_rate < 0.01

    return StyleDiffReport(
        total_paragraphs=len(all_paragraphs),
        matched_paragraphs=matched,
        mismatched_paragraphs=mismatched,
        difference_rate=difference_rate,
        diff_details=diff_details,
        scope_exclusions=exclusions,
        pass_v03=pass_v03,
    )


def assert_v03_compliance(
    report: StyleDiffReport,
    threshold: float = 0.01,
) -> None:
    """断言 V-03 样式差异率合规。"""
    if not report.pass_v03:
        raise StyleDiffAssertionError(report)

    assert report.difference_rate < threshold, (
        f"V-03 差异率 {report.difference_rate:.2%} 超过阈值 {threshold:.2%}"
        f"（不一致段落 {report.mismatched_paragraphs}/{report.total_paragraphs}）"
    )


def _extract_font_from_p(p_el: etree._Element) -> Optional[str]:
    """从 <w:p> 中提取第一个 <w:r> 的字体名称。"""
    for r in p_el.findall(f".//{W}r"):
        rPr = r.find(f"{W}rPr")
        if rPr is None:
            continue
        rFonts = rPr.find(f"{W}rFonts")
        if rFonts is not None:
            for attr in [f"{W}ascii", f"{W}hAnsi", f"{W}eastAsia"]:
                val = rFonts.get(attr)
                if val:
                    return val
    return None


def _extract_font_size_from_p(p_el: etree._Element) -> Optional[float]:
    """从 <w:p> 中提取第一个 <w:r> 的字号（磅）。"""
    for r in p_el.findall(f".//{W}r"):
        rPr = r.find(f"{W}rPr")
        if rPr is None:
            continue
        sz = rPr.find(f"{W}sz")
        if sz is not None:
            val = sz.get(f"{W}val")
            if val:
                return float(val) / 2.0
    return None


def _extract_alignment_from_p(p_el: etree._Element) -> Optional[str]:
    """从 <w:p> 中提取段落对齐方式。"""
    pPr = p_el.find(f"{W}pPr")
    if pPr is None:
        return None
    jc = pPr.find(f"{W}jc")
    if jc is not None:
        return jc.get(f"{W}val")
    return None


def _extract_bold_from_p(p_el: etree._Element) -> bool:
    """从 <w:p> 中提取第一个 <w:r> 的加粗状态。"""
    for r in p_el.findall(f".//{W}r"):
        rPr = r.find(f"{W}rPr")
        if rPr is None:
            continue
        if rPr.find(f"{W}b") is not None:
            return True
    return False


def _detect_v1_exclusions(docx_path: Path) -> List[str]:
    """检测 docx 中是否包含 V1 范围外的对象。"""
    exclusions: List[str] = []

    try:
        import zipfile
        with zipfile.ZipFile(docx_path) as zf:
            if "word/document.xml" not in zf.namelist():
                return exclusions

            tree = etree.fromstring(zf.read("word/document.xml"))

            if tree.find(f".//{W}sp") is not None:
                exclusions.append("SmartArt/图形对象")

            if tree.find(f".//{W}chart") is not None:
                exclusions.append("图表(Chart)")

            if tree.find(f".//{W}object") is not None:
                exclusions.append("OLE嵌入对象")

    except Exception:
        pass

    return exclusions


class TestV03DiffRate:
    """V-03 样式差异率测试用例 (SRS V10.5 §7.1)."""

    def test_diff_rate_within_threshold(
        self,
        sample_docx: Path,
        format_yaml_standard: Path,
    ) -> None:
        """差异率 < 1% 时应通过断言。"""
        import yaml
        from schema.models import FormatSchema, StyleDef, PageSetup, PaperSize, Orientation

        with open(format_yaml_standard) as f:
            data = yaml.safe_load(f)

        schema = FormatSchema(
            version=data["version"],
            metadata=data["metadata"],
            styles=[StyleDef(**s) for s in data["styles"]],
            numbering=[],
            page_setup=PageSetup(
                paper_size=PaperSize.A4,
                orientation=Orientation.PORTRAIT,
                top_margin_mm=25.4,
                bottom_margin_mm=25.4,
                left_margin_mm=25.4,
                right_margin_mm=25.4,
            ),
        )

        report = compute_v03_diff_rate(sample_docx, schema)

        assert_v03_compliance(report)
        assert report.difference_rate == 0.0
        assert report.mismatched_paragraphs == 0

    def test_diff_rate_exceeds_threshold_raises(
        self,
        temp_dir: Path,
        format_yaml_standard: Path,
    ) -> None:
        """差异率 ≥ 1% 时应抛出 StyleDiffAssertionError。"""
        import yaml
        from schema.models import FormatSchema, StyleDef, PageSetup

        mismatched_docx = temp_dir / "mismatched.docx"
        _create_mismatched_docx(mismatched_docx)

        with open(format_yaml_standard) as f:
            data = yaml.safe_load(f)

        schema = FormatSchema(
            version=data["version"],
            metadata=data["metadata"],
            styles=[StyleDef(**s) for s in data["styles"]],
            numbering=[],
            page_setup=PageSetup(),
        )

        report = compute_v03_diff_rate(mismatched_docx, schema)

        assert report.total_paragraphs == 3
        assert report.difference_rate == 1.0

        with pytest.raises(StyleDiffAssertionError) as exc_info:
            assert_v03_compliance(report)

        assert "V-03 样式差异率超标" in str(exc_info.value)

    def test_empty_document_zero_rate(self, empty_docx: Path) -> None:
        """空文档（0 段落）差异率为 0，应通过。"""
        from schema.models import FormatSchema

        schema = FormatSchema(styles=[])
        report = compute_v03_diff_rate(empty_docx, schema)

        assert report.total_paragraphs == 0
        assert report.difference_rate == 0.0
        assert report.pass_v03 is True

    def test_v1_exclusion_always_pass(
        self,
        temp_dir: Path,
        format_yaml_standard: Path,
    ) -> None:
        """包含 SmartArt/图表/OLE 的文档（V1 范围外），整体通过不计入差异。"""
        import yaml
        from schema.models import FormatSchema, StyleDef

        smartart_docx = temp_dir / "smartart.docx"
        _create_smartart_docx(smartart_docx)

        with open(format_yaml_standard) as f:
            data = yaml.safe_load(f)

        schema = FormatSchema(
            styles=[StyleDef(**s) for s in data["styles"]],
        )

        report = compute_v03_diff_rate(smartart_docx, schema, excluded_docx_path=smartart_docx)

        assert "SmartArt" in report.scope_exclusions
        assert report.pass_v03 is True


def _create_mismatched_docx(path: Path) -> None:
    """创建样式完全不匹配的测试文档。"""
    from zipfile import ZipFile

    with ZipFile(path, "w") as zf:
        zf.writestr(
            "[Content_Types].xml",
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
            '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
            '</Types>',
        )
        zf.writestr(
            "_rels/.rels",
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
            '</Relationships>',
        )
        zf.writestr(
            "word/document.xml",
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:body>'
            '<w:p><w:pPr><w:pStyle w:val="WrongStyle"/></w:pPr>'
            '<w:r><w:t>Para 1</w:t></w:r></w:p>'
            '<w:p><w:pPr><w:pStyle w:val="AnotherWrong"/></w:pPr>'
            '<w:r><w:t>Para 2</w:t></w:r></w:p>'
            '<w:p><w:pPr><w:pStyle w:val="ThirdWrong"/></w:pPr>'
            '<w:r><w:t>Para 3</w:t></w:r></w:p>'
            '</w:body></w:document>',
        )
        zf.writestr(
            "word/styles.xml",
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:style w:type="paragraph" w:styleId="WrongStyle">'
            '<w:name w:val="WrongStyle"/>'
            '<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>'
            '<w:sz w:val="48"/>'
            '</w:style>'
            '</w:styles>',
        )


def _create_smartart_docx(path: Path) -> None:
    """创建含 SmartArt 图形的测试文档。"""
    from zipfile import ZipFile

    with ZipFile(path, "w") as zf:
        zf.writestr(
            "[Content_Types].xml",
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
            '</Types>',
        )
        zf.writestr(
            "_rels/.rels",
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
            '</Relationships>',
        )
        zf.writestr(
            "word/document.xml",
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:body>'
            '<w:p><w:r><w:t>Normal paragraph</w:t></w:r></w:p>'
            '<w:p>'
            '<w:r>'
            '<w:drawing>'
            '<wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">'
            '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            '<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/smartart">'
            '<sm:graph xmlns:sm="http://schemas.microsoft.com/office/smartart/2010/main"/>'
            '</a:graphicData>'
            '</a:graphic>'
            '</wp:inline>'
            '</w:r>'
            '</w:p>'
            '</w:body></w:document>',
        )
