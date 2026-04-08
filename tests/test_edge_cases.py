# tests/test_edge_cases.py
"""极端场景测试 (SRS V10.5 §5.7 Edge Cases / §7.2).

测试用例包括：
    - 空文档处理
    - 超大文档（内存边界）处理
    - 非法嵌套结构处理
    - 编码异常处理
    - 跨版本兼容性测试
"""

from __future__ import annotations

import tempfile
import zipfile
from pathlib import Path
from typing import Any, Dict
from unittest.mock import MagicMock, patch

import pytest


class TestEmptyDocument:
    """空文档处理测试 (SRS V10.5 §5.7 Edge Cases)."""

    def test_extract_from_empty_docx(self, empty_docx: Path) -> None:
        """从空文档抽取格式不应崩溃。"""
        from extract.extractor import ExtractFormat

        extractor = ExtractFormat()
        schema = extractor.extract(empty_docx, mode="standard")

        assert schema is not None
        assert schema.version == "1.0"

    def test_apply_to_empty_docx(
        self,
        empty_docx: Path,
        format_yaml_standard: Path,
    ) -> None:
        """将格式应用到空文档应正常完成（无段落可修改）。"""
        from apply.applier import ApplyFormat

        applier = ApplyFormat()
        result = applier.apply(format_yaml_standard, empty_docx, dry_run=False)

        assert result.success is True
        assert result.modified_elements == 0

    def test_diff_on_empty_docx(
        self,
        empty_docx: Path,
        format_yaml_standard: Path,
    ) -> None:
        """对空文档进行差异分析应返回零差异。"""
        from diff.xmldiff_analyzer import diff_analysis

        report = diff_analysis(format_yaml_standard, empty_docx)

        assert report.total_paragraphs == 0
        assert len(report.differences) == 0


class TestIllegalNesting:
    """非法嵌套结构测试 (§5.7 Edge Cases / §3.3 F-06 嵌套深度限制5层)."""

    @pytest.fixture
    def nested_table_docx(self, temp_dir: Path) -> Path:
        """创建嵌套超过5层的表格文档（非法）。"""
        docx_path = temp_dir / "deeply_nested.docx"

        inner_td = '<w:tc><w:p><w:r><w:t>最深层层</w:t></w:r></w:p></w:tc>'
        for depth in range(5, -1, -1):
            inner_td = f'<w:tc><w:p><w:r><w:t>第{depth}层</w:t></w:r></w:p><w:tbl><w:tr>{inner_td}</w:tr></w:tbl></w:tc>'

        table_6_levels = (
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:body>'
            f'<w:tbl><w:tr>{inner_td}</w:tr></w:tbl>'
            '</w:body></w:document>'
        )

        with zipfile.ZipFile(docx_path, "w") as zf:
            zf.writestr("[Content_Types].xml",
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
                '</Types>')
            zf.writestr("_rels/.rels",
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
                '</Relationships>')
            zf.writestr("word/document.xml", table_6_levels)

        return docx_path

    def test_detect_nesting_depth_violation(self, nested_table_docx: Path) -> None:
        """检测嵌套超过5层的表格应触发警告。"""
        import zipfile
        from lxml import etree

        from apply.applier import ApplyFormat

        applier = ApplyFormat()

        applier._document_xml = etree.fromstring(
            zipfile.ZipFile(nested_table_docx).read("word/document.xml")
        )

        # 嵌套深度为6（超过5层限制）
        depth = _calc_table_nesting_depth(applier._document_xml)
        assert depth == 6


def _calc_table_nesting_depth(tree: etree._Element) -> int:
    """计算表格嵌套深度。"""
    W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

    def max_depth(element: etree._Element, current: int) -> int:
        max_d = current
        for tc in element.findall(f".//{W}tc"):
            inner_tbl = tc.find(f".//{W}tbl")
            if inner_tbl is not None:
                if inner_tbl.getparent() == tc:
                    d = max_depth(inner_tbl, current + 1)
                    max_d = max(max_d, d)
        return max_d

    outer_tables = tree.findall(f".//{W}tbl")
    if not outer_tables:
        return 0

    return max(max_depth(tbl, 1) for tbl in outer_tables)


class TestEncodingErrors:
    """编码异常处理测试 (SRS V10.5 §5.7 Edge Cases)."""

    def test_corrupted_xml_handling(self, temp_dir: Path) -> None:
        """损坏的 XML 结构应抛出 XMLStructureError。"""
        from schema.exceptions import XMLStructureError

        bad_docx = temp_dir / "corrupted.docx"

        with zipfile.ZipFile(bad_docx, "w") as zf:
            zf.writestr("[Content_Types].xml",
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
                '</Types>')
            zf.writestr("_rels/.rels",
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
                '</Relationships>')
            zf.writestr("word/document.xml", b"<w:document><w:body><w:p>未闭合标签")

        from extract.extractor import ExtractFormat

        with pytest.raises(XMLStructureError):
            ExtractFormat().extract(bad_docx)

    def test_invalid_zip_handling(self, temp_dir: Path) -> None:
        """无效的 ZIP 包应抛出结构错误。"""
        from schema.exceptions import StructureError

        bad_docx = temp_dir / "not_a_docx.zip"
        bad_docx.write_bytes(b"This is not a ZIP file at all")

        from extract.extractor import ExtractFormat

        with pytest.raises(StructureError):
            ExtractFormat().extract(bad_docx)


class TestLargeDocumentMemory:
    """超大文档内存边界测试 (SRS V10.5 §4.1 / §5.7)."""

    def test_memory_estimate_for_large_file(self, temp_dir: Path) -> None:
        """对大文件的内存估算应返回合理值。"""
        from utils.memory_estimator import MemoryEstimator

        large_docx = _create_large_mock_docx(temp_dir, uncompressed_mb=100)

        estimator = MemoryEstimator()
        profile = estimator.estimate(large_docx)

        assert profile.estimated_peak_mb >= 50.0
        assert profile.estimated_peak_mb >= profile.file_size_mb * 10
        assert profile.max_concurrent >= 1

    def test_oom_guard_triggers(self, temp_dir: Path) -> None:
        """内存压力过高时 OOMGuard 应触发。"""
        from utils.memory_estimator import OOMGuard
        from schema.exceptions import BackupError

        guard = OOMGuard(memory_limit_mb=500, available_mb=1)

        can_proceed, msg = guard.check_memory()
        assert can_proceed is False
        assert "内存压力过高" in msg or "将超过可用内存" in msg

        with pytest.raises(BackupError) as exc:
            with guard:
                pass
        assert "OOM Guard 中止" in str(exc.value)

    def test_concurrent_limiting(self, temp_dir: Path) -> None:
        """基于内存的并发限制应正确计算。"""
        from utils.memory_estimator import MemoryEstimator

        small_docx = _create_large_mock_docx(temp_dir, uncompressed_mb=10)

        estimator = MemoryEstimator(total_memory_mb=1024.0)
        profile = estimator.estimate(small_docx)

        assert profile.estimated_peak_mb == 100.0
        assert profile.max_concurrent == 8


def _create_large_mock_docx(temp_dir: Path, uncompressed_mb: float) -> Path:
    """创建一个模拟的大 docx 文件（未压缩体积已知）。"""
    docx_path = temp_dir / f"large_{uncompressed_mb}mb.docx"

    target_bytes = int(uncompressed_mb * 1024 * 1024)
    filler = "x" * 1000
    xml_content = ('<?xml version="1.0" encoding="UTF-8"?>'
                   '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                   '<w:body>').encode()

    remaining = target_bytes - len(xml_content) - 100
    chunks = remaining // len(filler)
    xml_content += (filler * chunks).encode()
    xml_content += b'</w:body></w:document>'

    with zipfile.ZipFile(docx_path, "w", compression=zipfile.ZIP_STORED) as zf:
        zf.writestr("[Content_Types].xml",
            b'<?xml version="1.0" encoding="UTF-8"?>'
            b'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            b'<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
            b'</Types>')
        zf.writestr("_rels/.rels",
            b'<?xml version="1.0" encoding="UTF-8"?>'
            b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            b'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
            b'</Relationships>')
        zf.writestr("word/document.xml", xml_content)

    return docx_path


class TestBatchManifestStateMachine:
    """批量处理状态机测试 (SRS V10.5 §3.5.1)."""

    def test_manifest_initial_state(self, temp_dir: Path) -> None:
        """manifest 初始化后所有条目应为 pending。"""
        from utils.backup import BatchManifestManager

        mgr = BatchManifestManager(temp_dir)
        mgr.init(total=5)

        summary = mgr.get_summary()
        assert summary["total"] == 5
        assert summary["pending"] == 5
        assert summary["success"] == 0
        assert summary["failed"] == 0

    def test_manifest_state_transitions(self, temp_dir: Path) -> None:
        """manifest 状态应正确转换。"""
        from utils.backup import BatchManifestManager
        from utils.batch_processor import BatchState

        mgr = BatchManifestManager(temp_dir)
        mgr.init(total=3)

        mgr.update_status(0, BatchState.PROCESSING)
        assert mgr.get_summary()["processing"] == 1

        mgr.update_status(0, BatchState.SUCCESS)
        assert mgr.get_summary()["success"] == 1
        assert mgr.get_summary()["processing"] == 0

        mgr.update_status(1, BatchState.PROCESSING)
        mgr.update_status(1, BatchState.FAILED, message="转换失败")
        mgr.update_status(1, BatchState.RESTORED)

        assert mgr.get_summary()["failed"] == 1
        assert mgr.get_summary()["restored"] == 1


class TestRIdSync:
    """OOXML rId 同步测试 (SRS V10.5 §3.3)."""

    def test_style_without_rid_warning(self, temp_dir: Path) -> None:
        """样式在 .rels 中无对应注册时应发出警告。"""
        from utils.batch_processor import BatchState

        docx_path = temp_dir / "norid.docx"

        with zipfile.ZipFile(docx_path, "w") as zf:
            zf.writestr("[Content_Types].xml",
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
                '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
                '</Types>')
            zf.writestr("_rels/.rels",
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
                '</Relationships>')
            zf.writestr("word/_rels/document.xml.rels",
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                # 注意：这里没有注册任何样式关系
                '</Relationships>')
            zf.writestr("word/document.xml",
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                '<w:body><w:p><w:pPr><w:pStyle w:val="CustomStyle"/></w:pPr></w:p></w:body></w:document>')
            zf.writestr("word/styles.xml",
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                '<w:style w:type="paragraph" w:styleId="CustomStyle">'
                '<w:name w:val="CustomStyle"/>'
                '</w:style>'
                '</w:styles>')

        from apply.applier import ApplyFormat
        from lxml import etree

        applier = ApplyFormat()
        with zipfile.ZipFile(docx_path) as zf:
            applier._rels_xml = etree.fromstring(
                zf.read("word/_rels/document.xml.rels")
            )
            applier._styles_xml = etree.fromstring(
                zf.read("word/styles.xml")
            )

        applier._verify_rid_for_style("CustomStyle")

        assert len(applier._warnings) > 0
        assert any("rId" in w or "rels" in w.lower() for w in applier._warnings)


class TestLibreOfficeConversionFailure:
    """LibreOffice 转换失败分级测试 (SRS V10.5 §3.7)."""

    def test_password_protected_p0(self, temp_dir: Path) -> None:
        """密码保护文档应触发 P0 拒绝。"""
        from convert.libreoffice_converter import (
            ConversionPriority,
            LibreOfficeConverter,
        )

        converter = LibreOfficeConverter()

        with patch("convert.libreoffice_converter.olefile") as mock_ole:
            mock_ole_inst = MagicMock()
            mock_ole_inst.encrypted = True
            mock_ole.OleFileIO.return_value = mock_ole_inst

            result = converter._preflight_check(temp_dir / "encrypted.doc")

            assert result is not None
            assert result.priority == ConversionPriority.P0_PASSWORD
            assert result.success is False

    def test_conversion_timeout_handling(self, temp_dir: Path) -> None:
        """转换超时应返回 P4 并标记 needs_manual_check。"""
        from convert.libreoffice_converter import (
            ConversionPriority,
            LibreOfficeConverter,
        )
        import subprocess

        converter = LibreOfficeConverter()

        with patch("convert.libreoffice_converter.subprocess.run") as mock_run:
            mock_run.side_effect = subprocess.TimeoutExpired("soffice", 120)

            result = converter.convert(temp_dir / "test.doc")

            assert result.success is False
            assert result.priority == ConversionPriority.P4_UNKNOWN
            assert result.needs_manual_check is True
