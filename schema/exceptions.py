# schema/exceptions.py
"""自定义异常树 (SRS V10.5 §5.5)."""


class NormalizerError(Exception):
    """基础异常类 — 所有 doc-normalizer 异常的父类."""

    def __init__(self, message: str, details: dict = None):
        super().__init__(message)
        self.message = message
        self.details = details or {}


# ─────────────────────────────────────────────────────────────────────────────
# StructureError — 结构相关错误
# ─────────────────────────────────────────────────────────────────────────────

class StructureError(NormalizerError):
    """结构相关错误 (SRS V10.5 §5.5).

    适用于：document.xml/styles.xml/numbering.xml 等核心XML结构异常。
    """

    pass


class XMLStructureError(StructureError):
    """XML 结构错误 — XML 解析/序列化失败."""
    pass


class DOCXStructureError(StructureError):
    """DOCX 包结构错误 — ZIP 包完整性/关系ID(rId)同步异常."""
    pass


class StyleNotFoundError(StructureError):
    """样式不存在错误 — 引用了目标文档中不存在的样式."""
    pass


class NumberingNotFoundError(StructureError):
    """编号定义不存在错误 — 引用了不存在的 abstractNum 或 num."""
    pass


class SectionPropertyError(StructureError):
    """分节属性错误 — sectPr 解析/应用失败 (包括 titlePg/rId 同步问题)."""
    pass


class BackupIntegrityError(StructureError):
    """备份完整性错误 — SHA-256 校验失败."""
    pass


class ManifestError(StructureError):
    """batch_manifest 错误 — 状态机转换非法/manifest 文件损坏."""
    pass


# ─────────────────────────────────────────────────────────────────────────────
# FormatError — 格式相关错误
# ─────────────────────────────────────────────────────────────────────────────

class FormatError(NormalizerError):
    """格式相关错误 (SRS V10.5 §5.5).

    适用于：样式属性冲突、列表编号不一致、页面设置校验失败。
    """
    pass


class StyleConflictError(FormatError):
    """样式冲突错误 — source_wins/target_wins 策略无法解决的分歧."""
    pass


class ManualNumberingConflictError(FormatError):
    """手动编号冲突错误 — 高风险手动编号删除/覆盖操作未确认."""
    pass


class PageMarginError(FormatError):
    """页边距错误 — 超出有效范围或精度不足."""
    pass


class NestingDepthError(FormatError):
    """嵌套深度错误 — 表格/列表嵌套超过5层限制."""
    pass


class FontFallbackError(FormatError):
    """字体回退错误 — 无法找到任何可用字体的字符."""
    pass


class UnsupportedStyleError(FormatError):
    """不支持的样式错误 — V1 不支持的样式类型 (SmartArt/图表等)."""
    pass


class DiffScopeError(FormatError):
    """差异范围错误 — 检测到 V1 范围外的对象 (SmartArt/图表/OLE)."""
    pass


# ─────────────────────────────────────────────────────────────────────────────
# ConversionError — 转换相关错误
# ─────────────────────────────────────────────────────────────────────────────

class ConversionError(NormalizerError):
    """转换相关错误 (SRS V10.5 §5.5).

    适用于：.doc → .docx 转换、LibreOffice 调用失败。
    """
    pass


class DOCConversionError(ConversionError):
    """DOC 转换错误 — LibreOffice 转换失败 (含 P0-P4 分级)."""
    pass


class LibreOfficeNotFoundError(ConversionError):
    """LibreOffice 未找到错误 — 未安装或版本低于 7.6."""
    pass


class PasswordProtectedError(ConversionError):
    """密码保护错误 — 文档受密码保护，拒绝处理 (P0)."""
    pass


class MacroStripError(ConversionError):
    """宏剥离错误 — strip-macros 失败 (P2)."""
    pass


class OLEObjectError(ConversionError):
    """OLE 对象错误 — OLE 对象处理失败 (P3)."""
    pass


class UnknownConversionError(ConversionError):
    """未知转换错误 — 记录日志，标记"需人工检查" (P4)."""
    pass


# ─────────────────────────────────────────────────────────────────────────────
# BackupError — 备份与回滚错误
# ─────────────────────────────────────────────────────────────────────────────

class BackupError(NormalizerError):
    """备份与回滚错误 (SRS V10.5 §3.5)."""
    pass


class DiskSpaceError(BackupError):
    """磁盘空间不足错误 — 可用空间 < 3x 文件大小."""
    pass


class BackupCreationError(BackupError):
    """备份创建错误 — 备份文件写入失败."""
    pass


class RollbackError(BackupError):
    """回滚错误 — 无法从备份恢复原文件."""
    pass


class VersionNotFoundError(BackupError):
    """版本不存在错误 — 指定的备份版本号无效."""
    pass


# OOXML rId 同步专用错误（挂载在 StructureError 下）
class OOXMLRelationError(DOCXStructureError):
    """OOXML 关系ID同步错误 — rId/rels 校验失败 (SRS V10.5 §3.3)."""
    pass
