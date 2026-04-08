# tests/conftest.py
"""pytest 配置与共享 fixtures (SRS V10.5 §5.7)."""

from __future__ import annotations

import tempfile
from pathlib import Path
from typing import Generator
from zipfile import ZipFile

import pytest


# ─────────────────────────────────────────────────────────────────────────────
# 临时目录 fixture
# ─────────────────────────────────────────────────────────────────────────────

@pytest.fixture
def temp_dir() -> Generator[Path, None, None]:
    """提供临时目录，测试结束后自动清理。"""
    with tempfile.TemporaryDirectory() as td:
        yield Path(td)


@pytest.fixture
def sample_docx(temp_dir: Path) -> Path:
    """创建一个包含基础结构的最小 .docx 文件。

    文件结构：
        word/document.xml  — 包含 3 个 <w:p> 段落
        word/styles.xml   — 包含 Normal 和 Heading1 样式
        word/numbering.xml
        word/settings.xml
        [Content_Types].xml
        _rels/.rels
        word/_rels/document.xml.rels
    """
    docx_path = temp_dir / "sample.docx"

    with ZipFile(docx_path, "w") as zf:
        # [Content_Types].xml
        zf.writestr(
            "[Content_Types].xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
            '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
            '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>'
            '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>'
            '</Types>',
        )

        # _rels/.rels
        zf.writestr(
            "_rels/.rels",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
            '</Relationships>',
        )

        # word/_rels/document.xml.rels
        zf.writestr(
            "word/_rels/document.xml.rels",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>'
            '</Relationships>',
        )

        # word/document.xml（3个 <w:p> 段落）
        zf.writestr(
            "word/document.xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:body>'
            '<w:p><w:pPr><w:pStyle w:val="Normal"/></w:pPr>'
            '<w:r><w:t>Paragraph 1 - Normal style</w:t></w:r></w:p>'
            '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>'
            '<w:r><w:t>Paragraph 2 - Heading1 style</w:t></w:r></w:p>'
            '<w:p><w:pPr><w:pStyle w:val="Normal"/></w:pPr>'
            '<w:r><w:t>Paragraph 3 - Normal style</w:t></w:r></w:p>'
            '<w:sectPr>'
            '<w:pgSz w:w="12240" w:h="15840"/>'
            '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>'
            '</w:sectPr>'
            '</w:body></w:document>',
        )

        # word/styles.xml
        zf.writestr(
            "word/styles.xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:style w:type="paragraph" w:styleId="Normal">'
            '<w:name w:val="Normal"/>'
            '<w:qFormat/>'
            '<w:pPr><w:jc w:val="both"/></w:pPr>'
            '<w:rPr>'
            '<w:rFonts w:ascii="宋体" w:hAnsi="宋体" w:eastAsia="宋体"/>'
            '<w:sz w:val="24"/>'
            '<w:color w:val="000000"/>'
            '</w:rPr>'
            '</w:style>'
            '<w:style w:type="paragraph" w:styleId="Heading1" w:basedOn="Normal">'
            '<w:name w:val="heading 1"/>'
            '<w:basedOn w:val="Normal"/>'
            '<w:qFormat/>'
            '<w:pPr><w:jc w:val="left"/></w:pPr>'
            '<w:rPr>'
            '<w:rFonts w:ascii="黑体" w:hAnsi="黑体" w:eastAsia="黑体"/>'
            '<w:b/><w:sz w:val="36"/>'
            '<w:color w:val="000000"/>'
            '</w:rPr>'
            '</w:style>'
            '</w:styles>',
        )

        # word/numbering.xml
        zf.writestr(
            "word/numbering.xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:abstractNum w:abstractNumId="0">'
            '<w:lvl w:ilvl="0">'
            '<w:start w:val="1"/>'
            '<w:numFmt w:val="decimal"/>'
            '<w:lvlText w:val="%1."/>'
            '<w:jc w:val="left"/>'
            '<w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>'
            '</w:lvl>'
            '</w:abstractNum>'
            '<w:num w:numId="1">'
            '<w:abstractNumId w:val="0"/>'
            '</w:num>'
            '</w:numbering>',
        )

        # word/settings.xml
        zf.writestr(
            "word/settings.xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:defaultTabStop w:val="720"/>'
            '</w:settings>',
        )

    return docx_path


@pytest.fixture
def empty_docx(temp_dir: Path) -> Path:
    """创建一个空 .docx（无段落内容，只有空 body）。"""
    docx_path = temp_dir / "empty.docx"

    with ZipFile(docx_path, "w") as zf:
        zf.writestr(
            "[Content_Types].xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
            '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
            '</Types>',
        )
        zf.writestr(
            "_rels/.rels",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
            '</Relationships>',
        )
        zf.writestr(
            "word/_rels/document.xml.rels",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
            '</Relationships>',
        )
        zf.writestr(
            "word/document.xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:body><w:sectPr>'
            '<w:pgSz w:w="12240" w:h="15840"/>'
            '</w:sectPr></w:body></w:document>',
        )
        zf.writestr(
            "word/styles.xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:style w:type="paragraph" w:styleId="Normal">'
            '<w:name w:val="Normal"/><w:qFormat/>'
            '</w:style>'
            '</w:styles>',
        )

    return docx_path


@pytest.fixture
def format_yaml_standard(temp_dir: Path) -> Path:
    """创建标准格式描述 YAML 文件（用于测试）。"""
    yaml_path = temp_dir / "format_standard.yaml"
    yaml_content = """\
version: "1.0"
metadata:
  created: "2026-04-01T00:00:00"
styles:
  - style_id: Normal
    name: Normal
    type: paragraph
    font_name: 宋体
    font_size_pt: 10.5
    bold: false
    italic: false
    underline: false
    color_rgb: "000000"
    alignment: both
    based_on: null
  - style_id: Heading1
    name: Heading1
    type: paragraph
    font_name: 黑体
    font_size_pt: 16.0
    bold: true
    italic: false
    underline: false
    color_rgb: "000000"
    alignment: left
    based_on: Normal
numbering: []
page_setup:
  paper_size: A4
  orientation: portrait
  top_margin_mm: 25.4
  bottom_margin_mm: 25.4
  left_margin_mm: 25.4
  right_margin_mm: 25.4
  gutter_mm: 0.0
  title_pg: false
  pg_num_start: 1
  pg_num_format: decimal
"""
    yaml_path.write_text(yaml_content, encoding="utf-8")
    return yaml_path
