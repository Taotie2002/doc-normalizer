# tests/test_manual_numbering_detection.py
"""手动编号检测测试 (SRS V10.5 §9.3 F-05 正则验证).

§9.3 F-05 提供的参考正则表达式：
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
"""

from __future__ import annotations

import re
from typing import List, Tuple

import pytest


MANUAL_NUMBERING_PATTERNS = {
    "arabic": re.compile(r"^[0-9]+[.、)]"),
    "chinese_numeric": re.compile(r"^[一二三四五六七八九十百]+[.、]\s"),
    "chinese_paren": re.compile(r"^（[一二三四五六七八九十百]+）\s"),
    "chinese_char1to3": re.compile(r"^[\u4e00-\u9fa5]{1,3}[.、]\s"),
    "tiangan": re.compile(r"^[甲乙丙丁戊己庚辛壬癸]+[.、]\s"),
    "tiangan_paren": re.compile(r"^（[甲乙丙丁戊己庚辛壬癸]+）\s"),
    "roman": re.compile(r"^[IVXLCDM]+[.、)]\s"),
}


class ManualNumberingDetector:
    """手动编号检测器."""

    def __init__(self):
        self._patterns = MANUAL_NUMBERING_PATTERNS

    def detect(self, text: str) -> List[Tuple[str, str, int]]:
        """检测文本中的手动编号。"""
        results: List[Tuple[str, str, int]] = []

        for number_type, pattern in self._patterns.items():
            match = pattern.match(text)
            if match:
                results.append((match.group(), number_type, match.start()))

        return results

    def is_manual_numbering(self, text: str) -> bool:
        """判断文本是否以手动编号开头。"""
        return bool(self.detect(text))


class TestManualNumberingDetection:
    """手动编号检测测试用例 (SRS V10.5 §9.3)."""

    @pytest.fixture
    def detector(self) -> ManualNumberingDetector:
        return ManualNumberingDetector()

    @pytest.mark.parametrize(
        "text,should_match",
        [
            ("1. 这是第一项", True),
            ("2. 这是第二项", True),
            ("10. 第十项", True),
            ("(3) 带括号的编号", True),
            ("9、第九项", True),
            ("100、第一百项", True),
            ("不是编号的文本", False),
            ("章1节的标题", False),
            ("123号编号", False),
            ("", False),
        ],
    )
    def test_arabic_pattern(self, detector: ManualNumberingDetector, text: str, should_match: bool) -> None:
        result = detector.is_manual_numbering(text)
        assert result == should_match, f"文本 '{text}' 应{'匹配' if should_match else '不匹配'}"

    @pytest.mark.parametrize(
        "text,should_match",
        [
            ("一、第一项", True),
            ("二、第二项", True),
            ("十、第十项", True),
            ("（三）带括号的编号", True),
            ("（十五）多字中文编号", True),
            ("三. 句号形式", True),
            ("这不是编号", False),
            ("的一般文本", False),
            ("公司名称三全", False),
        ],
    )
    def test_chinese_numeric_pattern(
        self, detector: ManualNumberingDetector, text: str, should_match: bool
    ) -> None:
        result = detector.is_manual_numbering(text)
        assert result == should_match, f"文本 '{text}' 应{'匹配' if should_match else '不匹配'}"

    @pytest.mark.parametrize(
        "text,should_match",
        [
            ("甲、第一项", True),
            ("乙、第二项", True),
            ("（丙）括号天干", True),
            ("癸、第十项", True),
            ("甲午年不是编号", False),
            ("甲乙丙丁连续", False),
        ],
    )
    def test_tiangan_pattern(
        self, detector: ManualNumberingDetector, text: str, should_match: bool
    ) -> None:
        result = detector.is_manual_numbering(text)
        assert result == should_match, f"文本 '{text}' 应{'匹配' if should_match else '不匹配'}"

    @pytest.mark.parametrize(
        "text,should_match",
        [
            ("I、第一部分", True),
            ("II、第二部分", True),
            ("III、第三部分", True),
            ("IV. 带点罗马数字", True),
            ("XII、十二", True),
            ("I am 不是编号", False),
            ("IVY 不是编号", False),
        ],
    )
    def test_roman_pattern(
        self, detector: ManualNumberingDetector, text: str, should_match: bool
    ) -> None:
        result = detector.is_manual_numbering(text)
        assert result == should_match, f"文本 '{text}' 应{'匹配' if should_match else '不匹配'}"

    def test_mixed_document_lines(self, detector: ManualNumberingDetector) -> None:
        """测试混合包含多种编号类型的文档行列表。"""
        lines = [
            "一、这是中文数字编号",
            "1. 阿拉伯数字编号",
            "甲、第一条",
            "II. 罗马数字",
            "这是一段普通文本，不是编号",
            "（三）括号中文编号",
            "10、两位数阿拉伯",
            "第123页不是编号",
        ]

        expected_matches = {0, 1, 2, 3, 5, 6}
        expected_no_match = {4, 7}

        for idx, line in enumerate(lines):
            is_match = detector.is_manual_numbering(line)
            if idx in expected_matches:
                assert is_match, f"行 {idx} '{line}' 应匹配但未匹配"
            else:
                assert not is_match, f"行 {idx} '{line}' 不应匹配但匹配了"

    def test_detect_returns_all_matches(self, detector: ManualNumberingDetector) -> None:
        """一个文本行可能同时匹配多个模式（取第一个）。"""
        results = detector.detect("一、第一项后面跟着1.阿拉伯")
        assert len(results) == 1
        assert results[0][1] == "chinese_numeric"

    def test_empty_text(self, detector: ManualNumberingDetector) -> None:
        """空文本不应匹配。"""
        assert detector.is_manual_numbering("") is False
        assert detector.is_manual_numbering("   ") is False

    def test_unicode_aware(self, detector: ManualNumberingDetector) -> None:
        """正则应正确处理 Unicode。"""
        assert detector.is_manual_numbering("一、【这不是编号'") is False
        assert detector.is_manual_numbering("一、【有编号】") is True
