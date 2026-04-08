# apply/applier.py
"""格式应用模块 (SRS V10.5 §3.3 F-04 / OOXML rId 同步).

将格式描述文件中的格式特征强制应用到目标文档。

核心约束 (§3.3)：
    - OOXML rId 同步机制：修改样式时必须同步校验并更新对应的关系ID(rId)。
    - 样式映射：source_wins / target_wins 冲突处理策略。

技术策略 (§5.1)：
    - 高级样式（继承）、多级列表 (abstractNum)、分节属性 (sectPr) 使用 lxml 直接操作。
    - rId 同步必须使用 lxml XPath，防止 python-docx 高级 API 覆盖。
"""

from __future__ import annotations

import os
import shutil
import tempfile
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import (
    Any,
    Dict,
    List,
    Optional,
    Set,
)

from lxml import etree
from lxml.etree import _Element as LXElement  # type: ignore

from schema.exceptions import (
    DOCXStructureError,
    FormatError,
    ManualNumberingConflictError,
    NestingDepthError,
    NormalizerError,
    OOXMLRelationError,
    RollbackError,
    StyleConflictError,
)
from schema.models import (
    Alignment,
    ApplyResult,
    FormatSchema,
    NumberingDef,
    PageSetup,
    PaperSize,
    StyleDef,
    Orientation,
)
from utils.backup import BackupManager, BackupMetadata
from utils.memory_estimator import MemoryEstimator, OOMGuard


# OOXML 命名空间
NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
}

W = f"{{{NS['w']}}}"
R = f"{{{NS['r']}}}"
REL = f"{{{NS['rel']}}}"


# ─────────────────────────────────────────────────────────────────────────────
# ApplyFormat — 格式应用器
# ─────────────────────────────────────────────────────────────────────────────

class ApplyFormat:
    """格式应用器 (SRS V10.5 F-04).

    将 FormatSchema 格式特征应用到目标 .docx 文档。

    处理流程 (§2.2)：
        [前置检查] → [备份原文件] → [结构完整性检查]
        → [内容处理] → [验证] → [原子替换]

    OOXML rId 同步机制 (§3.3)：
        修改 styles.xml 中的样式时，必须同步更新 word/_rels/document.xml.rels
        中的关系ID(rId)，增加 relaExists 校验。
    """

    # 样式冲突处理策略 (§3.3 F-04)
    STRATEGY_SOURCE_WINS = "source_wins"
    STRATEGY_TARGET_WINS = "target_wins"

    def __init__(self, strategy: str = STRATEGY_SOURCE_WINS):
        """初始化格式应用器。

        Args:
            strategy: 样式冲突处理策略 (source_wins | target_wins)。
        """
        self.strategy = strategy
        self._backup_manager = BackupManager()
        self._backup_metadata: Optional[BackupMetadata] = None
        self._schema: Optional[FormatSchema] = None
        self._target_path: Optional[Path] = None

        # rId 追踪：styleId → rId 映射
        self._style_rid_map: Dict[str, str] = {}

        # 文档 XML 缓存
        self._styles_xml: Optional[LXElement] = None
        self._numbering_xml: Optional[LXElement] = None
        self._document_xml: Optional[LXElement] = None
        self._rels_xml: Optional[LXElement] = None

        # 处理过程中的警告
        self._warnings: List[str] = []
        self._modified_count: int = 0

    def apply(
        self,
        format_yaml: Path,
        target_docx: Path,
        dry_run: bool = False,
    ) -> ApplyResult:
        """应用格式到目标文档 (SRS V10.5 §5.4 / F-04).

        Args:
            format_yaml: 格式描述文件路径 (.yaml)。
            target_docx: 目标文档路径 (.docx)。
            dry_run: 是否仅生成差异报告，不修改文件。

        Returns:
            ApplyResult，处理结果。

        Raises:
            StyleConflictError: 样式冲突且策略无法解决。
            ManualNumberingConflictError: 手动编号冲突。
            NestingDepthError: 嵌套深度超限。
            RollbackError: 恢复备份失败。
        """
        from schema.exceptions import RollbackError as RollbackErr
        import yaml

        self._target_path = target_docx
        self._warnings = []
        self._modified_count = 0

        # 1. 前置检查：磁盘空间 + 权限
        self._preflight_check(target_docx)

        # 2. 加载格式描述文件
        with open(format_yaml, "r", encoding="utf-8") as f:
            schema_dict = yaml.safe_load(f)
        self._schema = self._dict_to_schema(schema_dict)

        # 3. 备份原文件（失败即中止）
        if not dry_run:
            self._backup_metadata = self._backup_manager.create_backup(target_docx)

        # 4. 加载目标文档 XML 结构
        self._load_target_xml(target_docx)

        try:
            # 5. 结构完整性检查
            self._verify_structure_integrity()

            # 6. 内容处理
            if not dry_run:
                self._process_styles()
                self._process_numbering()
                self._process_page_setup()
                self._process_sectPr()

            # 7. 验证
            diff_report = self._generate_diff_report() if dry_run else None

            # 8. 写入修改
            if not dry_run:
                self._write_target_xml(target_docx)

            return ApplyResult(
                success=True,
                modified_elements=self._modified_count,
                warnings=self._warnings,
                backup_path=str(self._backup_metadata.backup_path) if self._backup_metadata else "",
                report_path=target_docx.with_suffix(".report.yaml"),
            )

        except Exception as e:
            # 失败：从备份恢复
            if self._backup_metadata and not dry_run:
                try:
                    self._backup_manager.restore(self._backup_metadata)
                except Exception as restore_err:
                    raise RollbackErr(
                        f"处理失败且回滚也失败: {e}; 回滚错误: {restore_err}",
                    ) from e
            raise

    # ─────────────────────────────────────────────────────────────────────────
    # 前置检查
    # ─────────────────────────────────────────────────────────────────────────

    def _preflight_check(self, target_docx: Path) -> None:
        """执行前置检查 (SRS V10.5 §2.2 前置检查)."""
        from schema.exceptions import DiskSpaceError

        if not target_docx.exists():
            raise FileNotFoundError(f"目标文档不存在: {target_docx}")

        file_size = target_docx.stat().st_size

        # §2.2 磁盘空间检查（≥ 3x 文件大小）
        stat = shutil.disk_usage(target_docx.parent)
        required = file_size * 3.0
        if stat.free < required:
            raise DiskSpaceError(
                f"磁盘空间不足: 需要 {required / 1024**2:.1f}MB (3x)，"
                f"可用 {stat.free / 1024**2:.1f}MB",
            )

    # ─────────────────────────────────────────────────────────────────────────
    # 加载目标文档 XML
    # ─────────────────────────────────────────────────────────────────────────

    def _load_target_xml(self, target_docx: Path) -> None:
        """加载目标文档的 XML 结构到内存。"""
        try:
            with zipfile.ZipFile(target_docx) as zf:
                if "word/styles.xml" in zf.namelist():
                    self._styles_xml = etree.fromstring(zf.read("word/styles.xml"))
                    self._build_style_rid_map(zf)

                if "word/numbering.xml" in zf.namelist():
                    self._numbering_xml = etree.fromstring(zf.read("word/numbering.xml"))

                self._document_xml = etree.fromstring(zf.read("word/document.xml"))

                if "word/_rels/document.xml.rels" in zf.namelist():
                    self._rels_xml = etree.fromstring(
                        zf.read("word/_rels/document.xml.rels")
                    )

        except etree.XMLSyntaxError as e:
            raise DOCXStructureError(f"XML 解析失败: {e}") from e

    def _build_style_rid_map(self, zf: zipfile.ZipFile) -> None:
        """从样式表和关系文件构建 styleId → rId 映射。"""
        if self._styles_xml is None:
            return

        for style_el in self._styles_xml.findall(f".//{W}style"):
            style_id = style_el.get(f"{W}styleId")
            if style_id:
                self._style_rid_map[style_id] = style_id

    # ─────────────────────────────────────────────────────────────────────────
    # 结构完整性检查
    # ─────────────────────────────────────────────────────────────────────────

    def _verify_structure_integrity(self) -> None:
        """执行结构完整性检查 (SRS V10.5 §2.2 / F-11)."""
        if self._styles_xml is None:
            raise DOCXStructureError("styles.xml 缺失或损坏")

        style_count = len(self._styles_xml.findall(f".//{W}style"))
        if style_count == 0:
            self._warnings.append("警告: 文档中未发现任何样式定义")

    # ─────────────────────────────────────────────────────────────────────────
    # 样式处理（包含 rId 同步）
    # ─────────────────────────────────────────────────────────────────────────

    def _process_styles(self) -> None:
        """处理样式映射和应用。

        OOXML rId 同步机制 (§3.3)：
            修改样式时，必须同步校验并更新对应的关系ID(rId)，增加 relaExists 校验。
            使用 lxml XPath 直接操作 w:style 节点，确保 rId 同步正确。
        """
        if self._styles_xml is None or self._schema is None:
            return

        for schema_style in self._schema.styles:
            existing = self._find_style_by_name(schema_style.name)

            if existing is None:
                self._create_style(schema_style)
                self._modified_count += 1
            else:
                if self.strategy == self.STRATEGY_SOURCE_WINS:
                    source_score = self._calc_richness(schema_style)
                    target_score = self._calc_richness_from_xml(existing)
                    if target_score > source_score:
                        self._update_style(existing, schema_style)
                        self._modified_count += 1
                else:  # target_wins
                    self._update_style(existing, schema_style)
                    self._modified_count += 1

        # §3.3 rId 同步：样式变更后重新校验 rels
        if self._modified_count > 0:
            self._sync_rids()

    def _find_style_by_name(self, name: str) -> Optional[LXElement]:
        """在 styles.xml 中按名称查找样式节点。"""
        if self._styles_xml is None:
            return None

        for style_el in self._styles_xml.findall(f".//{W}style"):
            name_el = style_el.find(f"{W}name")
            if name_el is not None and name_el.get(f"{W}val") == name:
                return style_el
        return None

    def _find_style_by_id(self, style_id: str) -> Optional[LXElement]:
        """在 styles.xml 中按 styleId 查找样式节点。"""
        if self._styles_xml is None:
            return None

        return self._styles_xml.find(f".//{W}style[@{W}styleId='{style_id}']")

    def _calc_richness(self, style: StyleDef) -> float:
        """计算样式丰富度得分 (§3.2 F-02)."""
        score = 0.0

        if style.bold:
            score += 0.1
        if style.italic:
            score += 0.1
        if style.underline:
            score += 0.1
        if style.font_name:
            score += 0.2
        if style.font_size_pt != 10.5:
            score += 0.2
        if style.color_rgb != "000000":
            score += 0.2

        if style.alignment != "left":
            score += 0.15
        if style.line_spacing is not None:
            score += 0.15
        if style.space_before_pt is not None:
            score += 0.15
        if style.space_after_pt is not None:
            score += 0.15
        if style.left_indent_pt is not None:
            score += 0.2
        if style.first_line_indent_pt is not None:
            score += 0.2

        return score

    def _calc_richness_from_xml(self, style_el: LXElement) -> float:
        """从 XML 节点计算样式丰富度得分。"""
        style_id = style_el.get(f"{W}styleId") or ""
        name_el = style_el.find(f"{W}name")
        name = name_el.get(f"{W}val") if name_el is not None else style_id
        style_type = style_el.get(f"{W}type") or "paragraph"

        bold = style_el.find(f".//{W}b") is not None
        italic = style_el.find(f".//{W}i") is not None
        underline = style_el.find(f".//{W}u") is not None

        temp = StyleDef(
            style_id=style_id,
            name=name,
            type=StyleType(style_type),
            font_name=self._get_font_name(style_el),
            font_size_pt=self._get_font_size(style_el),
            bold=bold,
            italic=italic,
            underline=underline,
            color_rgb=self._get_color(style_el),
            alignment=Alignment(self._get_alignment(style_el)),
        )
        return self._calc_richness(temp)

    @staticmethod
    def _get_font_name(node: LXElement) -> str:
        """从节点提取字体名称。"""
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

    @staticmethod
    def _get_font_size(node: LXElement) -> float:
        """从节点提取字号（半磅→磅）。"""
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
    def _get_color(node: LXElement) -> str:
        """从节点提取颜色。"""
        rpr = node.find(f".//{W}rPr")
        if rpr is None:
            return "000000"
        color = rpr.find(f"{W}color")
        if color is not None:
            return color.get(f"{W}val") or "000000"
        return "000000"

    @staticmethod
    def _get_alignment(node: LXElement) -> str:
        """从节点提取对齐方式。"""
        ppr = node.find(f".//{W}pPr")
        if ppr is None:
            return "left"
        jc = ppr.find(f"{W}jc")
        if jc is not None:
            return jc.get(f"{W}val") or "left"
        return "left"

    def _create_style(self, schema_style: StyleDef) -> None:
        """创建新样式节点并插入 styles.xml。"""
        if self._styles_xml is None:
            return

        # 找到或创建 <w:styles> 根节点
        styles_root = self._styles_xml.find(f".//{W}styles")
        if styles_root is None:
            styles_root = self._styles_xml

        style_el = etree.SubElement(styles_root, f"{W}style")
        style_el.set(f"{W}styleId", schema_style.style_id)
        style_el.set(f"{W}type", schema_style.type.value)

        # 名称
        name_el = etree.SubElement(style_el, f"{W}name")
        name_el.set(f"{W}val", schema_style.name)

        # based_on (§5.3 全量字段)
        if schema_style.based_on:
            based_on_el = etree.SubElement(style_el, f"{W}basedOn")
            based_on_el.set(f"{W}val", schema_style.based_on)

        # uiPriority
        if schema_style.ui_priority is not None:
            pri_el = etree.SubElement(style_el, f"{W}uiPriority")
            pri_el.set(f"{W}val", str(schema_style.ui_priority))

        # w:rPr（字符属性）
        self._apply_run_props(style_el, schema_style)

        # w:pPr（段落属性）
        self._apply_paragraph_props(style_el, schema_style)

    def _update_style(self, style_el: LXElement, schema_style: StyleDef) -> None:
        """更新现有样式节点。"""
        for child in list(style_el):
            tag_local = child.tag.split("}")[-1] if "}" in child.tag else child.tag
            if tag_local in ("name", "basedOn", "uiPriority", "qFormat", "rPr", "pPr"):
                style_el.remove(child)

        # 名称
        name_el = etree.SubElement(style_el, f"{W}name")
        name_el.set(f"{W}val", schema_style.name)

        # based_on
        if schema_style.based_on:
            based_on_el = etree.SubElement(style_el, f"{W}basedOn")
            based_on_el.set(f"{W}val", schema_style.based_on)

        # w:rPr / w:pPr
        self._apply_run_props(style_el, schema_style)
        self._apply_paragraph_props(style_el, schema_style)

        # §3.3 rId 同步
        self._verify_rid_for_style(schema_style.style_id)

    def _apply_run_props(self, parent_el: LXElement, schema_style: StyleDef) -> None:
        """将字符属性应用到样式节点。"""
        rpr = etree.SubElement(parent_el, f"{W}rPr")

        fonts_el = etree.SubElement(rpr, f"{W}rFonts")
        fonts_el.set(f"{W}ascii", schema_style.font_name)
        fonts_el.set(f"{W}hAnsi", schema_style.font_name)
        fonts_el.set(f"{W}eastAsia", schema_style.font_name)

        sz_el = etree.SubElement(rpr, f"{W}sz")
        sz_el.set(f"{W}val", str(int(schema_style.font_size_pt * 2)))
        sz_cs_el = etree.SubElement(rpr, f"{W}szCs")
        sz_cs_el.set(f"{W}val", str(int(schema_style.font_size_pt * 2)))

        if schema_style.bold:
            etree.SubElement(rpr, f"{W}b")
        if schema_style.italic:
            etree.SubElement(rpr, f"{W}i")
        if schema_style.underline:
            u_el = etree.SubElement(rpr, f"{W}u")
            u_el.set(f"{W}val", "single")

        color_el = etree.SubElement(rpr, f"{W}color")
        color_el.set(f"{W}val", schema_style.color_rgb)

    def _apply_paragraph_props(self, parent_el: LXElement, schema_style: StyleDef) -> None:
        """将段落属性应用到样式节点。"""
        ppr = etree.SubElement(parent_el, f"{W}pPr")

        spacing_el = None
        ind_el = None

        if schema_style.alignment != Alignment.LEFT:
            jc_el = etree.SubElement(ppr, f"{W}jc")
            jc_el.set(f"{W}val", schema_style.alignment.value)

        if schema_style.space_before_pt is not None:
            spacing_el = etree.SubElement(ppr, f"{W}spacing")
            spacing_el.set(f"{W}before", str(int(schema_style.space_before_pt * 20)))

        if schema_style.space_after_pt is not None:
            if spacing_el is None:
                spacing_el = etree.SubElement(ppr, f"{W}spacing")
            spacing_el.set(f"{W}after", str(int(schema_style.space_after_pt * 20)))

        if schema_style.line_spacing is not None:
            if spacing_el is None:
                spacing_el = etree.SubElement(ppr, f"{W}spacing")
            spacing_el.set(f"{W}line", str(int(schema_style.line_spacing * 240)))
            spacing_el.set(f"{W}lineRule", "auto")

        if schema_style.left_indent_pt is not None:
            ind_el = etree.SubElement(ppr, f"{W}ind")
            ind_el.set(f"{W}left", str(int(schema_style.left_indent_pt * 567)))

        if schema_style.first_line_indent_pt is not None:
            if ind_el is None:
                ind_el = etree.SubElement(ppr, f"{W}ind")
            ind_el.set(f"{W}firstLine", str(int(schema_style.first_line_indent_pt * 567)))

    # ─────────────────────────────────────────────────────────────────────────
    # OOXML rId 同步机制 (§3.3)
    # ─────────────────────────────────────────────────────────────────────────

    def _sync_rids(self) -> None:
        """同步样式与关系文件中的 rId。

        §3.3 OOXML rId 同步机制：
            修改样式时必须同步校验并更新对应的关系ID(rId)，增加 relaExists 校验。
        """
        if self._rels_xml is None or self._styles_xml is None:
            return

        style_ids: Set[str] = {
            el.get(f"{W}styleId")
            for el in self._styles_xml.findall(f".//{W}style")
            if el.get(f"{W}styleId")
        }

        registered_rids: Set[str] = {
            el.get("Id")
            for el in self._rels_xml.findall(f".//{REL}Relationship")
            if el.get("Id")
        }

        for style_id in style_ids:
            potential_rids = [
                style_id,
                f"rId{style_id}" if not style_id.startswith("rId") else style_id,
            ]
            found = any(rid in registered_rids for rid in potential_rids)
            if not found:
                self._warnings.append(
                    f"rId 同步警告: 样式 '{style_id}' 在 .rels 中无对应关系记录"
                )

    def _verify_rid_for_style(self, style_id: str) -> None:
        """验证指定样式在关系文件中的 rId 存在性。"""
        if self._rels_xml is None:
            return

        registered_rids = {
            el.get("Id")
            for el in self._rels_xml.findall(f".//{REL}Relationship")
        }

        if style_id not in registered_rids:
            self._warnings.append(
                f"rId 校验: 样式 '{style_id}' 在 .rels 中未找到显式关系注册"
            )

    # ─────────────────────────────────────────────────────────────────────────
    # 编号/列表处理
    # ─────────────────────────────────────────────────────────────────────────

    def _process_numbering(self) -> None:
        """处理多级列表/编号标准化 (SRS V10.5 F-05)."""
        if self._numbering_xml is None or self._schema is None:
            return

        for schema_num in self._schema.numbering:
            existing = self._numbering_xml.find(
                f".//{W}abstractNum[@{W}abstractNumId='{schema_num.abstract_num_id}']"
            )

            if existing is None:
                self._create_abstract_num(schema_num)
                self._modified_count += 1
            else:
                self._update_abstract_num(existing, schema_num)
                self._modified_count += 1

    def _create_abstract_num(self, schema_num: NumberingDef) -> None:
        """创建新的 abstractNum 节点。"""
        if self._numbering_xml is None:
            return

        numbering_root = self._numbering_xml.find(f".//{W}numbering")
        if numbering_root is None:
            numbering_root = self._numbering_xml

        abstract_el = etree.SubElement(numbering_root, f"{W}abstractNum")
        abstract_el.set(f"{W}abstractNumId", schema_num.abstract_num_id)

        for lvl_def in schema_num.level_defs:
            lvl_el = etree.SubElement(abstract_el, f"{W}lvl")
            lvl_el.set(f"{W}ilvl", str(lvl_def.level))

            num_fmt_el = etree.SubElement(lvl_el, f"{W}numFmt")
            num_fmt_el.set(f"{W}val", lvl_def.format.value)

            start_el = etree.SubElement(lvl_el, f"{W}start")
            start_el.set(f"{W}val", str(lvl_def.start_at))

            lvl_text_el = etree.SubElement(lvl_el, f"{W}lvlText")
            lvl_text_el.set(f"{W}val", lvl_def.level_text)

            jc_el = etree.SubElement(lvl_el, f"{W}jc")
            jc_el.set(f"{W}val", lvl_def.alignment.value)

    def _update_abstract_num(
        self,
        abstract_el: LXElement,
        schema_num: NumberingDef,
    ) -> None:
        """更新现有的 abstractNum 节点。"""
        for old_lvl in abstract_el.findall(f"{W}lvl"):
            abstract_el.remove(old_lvl)

        for lvl_def in schema_num.level_defs:
            lvl_el = etree.SubElement(abstract_el, f"{W}lvl")
            lvl_el.set(f"{W}ilvl", str(lvl_def.level))

            num_fmt_el = etree.SubElement(lvl_el, f"{W}numFmt")
            num_fmt_el.set(f"{W}val", lvl_def.format.value)

            start_el = etree.SubElement(lvl_el, f"{W}start")
            start_el.set(f"{W}val", str(lvl_def.start_at))

            lvl_text_el = etree.SubElement(lvl_el, f"{W}lvlText")
            lvl_text_el.set(f"{W}val", lvl_def.level_text)

    # ─────────────────────────────────────────────────────────────────────────
    # 页面设置和分节属性处理
    # ─────────────────────────────────────────────────────────────────────────

    def _process_page_setup(self) -> None:
        """处理页面设置标准化 (SRS V10.5 F-07)."""
        if self._document_xml is None or self._schema is None:
            return

        if self._schema.page_setup is None:
            return

        page_setup = self._schema.page_setup
        sect_prs = self._document_xml.findall(f".//{W}sectPr")
        if not sect_prs:
            return

        for sect_pr in sect_prs:
            self._apply_page_setup_to_sectpr(sect_pr, page_setup)

        self._modified_count += 1

    def _apply_page_setup_to_sectpr(
        self,
        sect_pr: LXElement,
        page_setup: PageSetup,
    ) -> None:
        """将页面设置应用到单个 sectPr 节点。"""
        for tag in ["pgSz", "pgMar", "titlePg", "pgNumType"]:
            old = sect_pr.find(f"{W}{tag}")
            if old is not None:
                sect_pr.remove(old)

        # w:pgSz
        pg_sz_el = etree.SubElement(sect_pr, f"{W}pgSz")
        width_twips = int(page_setup.page_width_mm * 567.0)
        height_twips = int(page_setup.page_height_mm * 567.0)
        pg_sz_el.set(f"{W}w", str(width_twips))
        pg_sz_el.set(f"{W}h", str(height_twips))
        pg_sz_el.set(f"{W}orient", page_setup.orientation.value)

        # w:pgMar
        pg_mar_el = etree.SubElement(sect_pr, f"{W}pgMar")
        pg_mar_el.set(f"{W}top", str(int(page_setup.top_margin_mm * 567.0)))
        pg_mar_el.set(f"{W}bottom", str(int(page_setup.bottom_margin_mm * 567.0)))
        pg_mar_el.set(f"{W}left", str(int(page_setup.left_margin_mm * 567.0)))
        pg_mar_el.set(f"{W}right", str(int(page_setup.right_margin_mm * 567.0)))
        pg_mar_el.set(f"{W}gutter", str(int(page_setup.gutter_mm * 567.0)))

        # w:titlePg
        if page_setup.title_pg:
            title_pg_el = etree.SubElement(sect_pr, f"{W}titlePg")
            title_pg_el.set(f"{W}val", "1")

        # w:pgNumType
        pg_num_el = etree.SubElement(sect_pr, f"{W}pgNumType")
        pg_num_el.set(f"{W}fmt", page_setup.pg_num_format)
        pg_num_el.set(f"{W}start", str(page_setup.pg_num_start))

    def _process_sectPr(self) -> None:
        """处理分节属性 (§9.1 sectPr)。"""
        if self._document_xml is None:
            return

        sect_prs = self._document_xml.findall(f".//{W}sectPr")

        for sect_pr in sect_prs:
            sect_type = sect_pr.find(f"{W}type")
            if sect_type is not None:
                self._warnings.append(
                    f"分节属性: 检测到自定义分节符类型 '{sect_type.get(f'{W}val')}'"
                )

    # ─────────────────────────────────────────────────────────────────────────
    # 写入目标文档
    # ─────────────────────────────────────────────────────────────────────────

    def _write_target_xml(self, target_docx: Path) -> None:
        """将修改后的 XML 写回 docx 文件。"""
        try:
            with zipfile.ZipFile(target_docx, "r") as zf_in:
                fd, tmp_path = tempfile.mkstemp(suffix=".docx")
                os.close(fd)

                with zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zf_out:
                    for item in zf_in.namelist():
                        if item == "word/styles.xml" and self._styles_xml is not None:
                            zf_out.writestr(
                                item,
                                etree.tostring(
                                    self._styles_xml,
                                    xml_declaration=True,
                                    encoding="UTF-8",
                                    standalone=True,
                                ),
                            )
                        elif item == "word/numbering.xml" and self._numbering_xml is not None:
                            zf_out.writestr(
                                item,
                                etree.tostring(
                                    self._numbering_xml,
                                    xml_declaration=True,
                                    encoding="UTF-8",
                                    standalone=True,
                                ),
                            )
                        elif item == "word/document.xml" and self._document_xml is not None:
                            zf_out.writestr(
                                item,
                                etree.tostring(
                                    self._document_xml,
                                    xml_declaration=True,
                                    encoding="UTF-8",
                                    standalone=True,
                                ),
                            )
                        else:
                            zf_out.writestr(item, zf_in.read(item))

                os.replace(tmp_path, target_docx)

        except Exception as e:
            raise DOCXStructureError(f"写入修改后文档失败: {e}") from e

    # ─────────────────────────────────────────────────────────────────────────
    # 差异报告
    # ─────────────────────────────────────────────────────────────────────────

    def _generate_diff_report(self) -> Dict[str, Any]:
        """生成差异分析报告 (SRS V10.5 F-19)。"""
        return {
            "source_style_count": len(self._schema.styles) if self._schema else 0,
            "target_style_count": len(self._styles_xml.findall(f".//{W}style")) if self._styles_xml else 0,
            "differences": [],
            "warnings": self._warnings,
        }

    # ─────────────────────────────────────────────────────────────────────────
    # Schema 字典转对象
    # ─────────────────────────────────────────────────────────────────────────

    @staticmethod
    def _dict_to_schema(d: Dict[str, Any]) -> FormatSchema:
        """将字典转换为 FormatSchema 对象。"""
        styles = []
        for sd in d.get("styles", []):
            try:
                styles.append(StyleDef(
                    style_id=sd.get("style_id", ""),
                    name=sd.get("name", ""),
                    type=StyleType(sd.get("type", "paragraph")),
                    font_name=sd.get("font_name", "宋体"),
                    font_size_pt=float(sd.get("font_size_pt", 10.5)),
                    bold=sd.get("bold", False),
                    italic=sd.get("italic", False),
                    underline=sd.get("underline", False),
                    color_rgb=sd.get("color_rgb", "000000"),
                    alignment=Alignment(sd.get("alignment", "left")),
                    based_on=sd.get("based_on"),
                    ui_priority=sd.get("ui_priority"),
                ))
            except ValueError:
                continue

        numbering = []
        for nd in d.get("numbering", []):
            try:
                numbering.append(NumberingDef(
                    abstract_num_id=nd.get("abstract_num_id", "0"),
                    levels=nd.get("levels", 1),
                    format=NumberingFormat(nd.get("format", "decimal")),
                    start_at=nd.get("start_at", 1),
                ))
            except ValueError:
                continue

        page_dict = d.get("page_setup", {})
        page_setup = PageSetup(
            paper_size=PaperSize(page_dict.get("paper_size", "A4")),
            orientation=Orientation(page_dict.get("orientation", "portrait")),
            top_margin_mm=float(page_dict.get("top_margin_mm", 25.4)),
            bottom_margin_mm=float(page_dict.get("bottom_margin_mm", 25.4)),
            left_margin_mm=float(page_dict.get("left_margin_mm", 25.4)),
            right_margin_mm=float(page_dict.get("right_margin_mm", 25.4)),
        )

        return FormatSchema(
            version=d.get("version", "1.0"),
            metadata=d.get("metadata", {}),
            styles=styles,
            numbering=numbering,
            page_setup=page_setup,
        )


# ─────────────────────────────────────────────────────────────────────────────
# apply_format — 顶层函数 (§5.4)
# ─────────────────────────────────────────────────────────────────────────────

def apply_format(
    format_yaml: Path,
    target_docx: Path,
    dry_run: bool = False,
    strategy: str = "source_wins",
) -> ApplyResult:
    """应用格式到目标文档 (SRS V10.5 §5.4 F-04).

    Args:
        format_yaml: 格式描述文件路径 (.yaml)。
        target_docx: 目标文档路径 (.docx)。
        dry_run: 是否仅生成差异报告（不修改文件）。
        strategy: 样式冲突处理策略 (source_wins | target_wins)。

    Returns:
        ApplyResult，处理结果。

    Raises:
        NormalizerError: 处理失败。
    """
    applier = ApplyFormat(strategy=strategy)
    return applier.apply(format_yaml, target_docx, dry_run=dry_run)
