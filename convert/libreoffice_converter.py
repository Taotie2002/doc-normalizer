# convert/libreoffice_converter.py
"""DOC 转换模块 (SRS V10.5 §3.7 F-15).

使用 subprocess 封装 LibreOffice 调用，实现分级容错机制（P0-P4）。

优先级定义 (§3.7 F-15)：

    P0 — 密码保护文档：直接报告"不支持加密文档"，跳过
    P1 — 文档结构损坏：报告"文档损坏"，跳过
    P2 — 宏/VBA问题：尝试 strip-macros 后重试
    P3 — OLE对象问题：尝试跳过 OLE 后重试
    P4 — 其他未知错误：记录日志，标记"需人工检查"

重试机制：
    首次失败 → 记录详细错误
    5分钟后重试1次
    第二次失败 → 标记失败，通知用户

备选方案：
    1. 优先：LibreOffice
    2. 备选：unoconv（基于 LibreOffice）
    3. 极端：Pandoc
"""

from __future__ import annotations

import logging
import re
import shutil
import subprocess
import tempfile
import time
from dataclasses import dataclass
from enum import IntEnum
from pathlib import Path
from typing import Optional, Tuple

from schema.exceptions import (
    ConversionError,
    DOCConversionError,
    LibreOfficeNotFoundError,
    MacroStripError,
    OLEObjectError,
    PasswordProtectedError,
    UnknownConversionError,
)

logger = logging.getLogger(__name__)


# ─────────────────────────────────────────────────────────────────────────────
# 异常优先级定义
# ─────────────────────────────────────────────────────────────────────────────

class ConversionPriority(IntEnum):
    """转换异常优先级 (§3.7 F-15)."""
    P0_PASSWORD = 0
    P1_STRUCTURE = 1
    P2_MACRO = 2
    P3_OLE = 3
    P4_UNKNOWN = 4


# ─────────────────────────────────────────────────────────────────────────────
# 转换结果
# ─────────────────────────────────────────────────────────────────────────────

@dataclass
class ConversionResult:
    """转换结果."""
    success: bool
    output_path: Optional[Path]
    priority: Optional[ConversionPriority]
    error_message: str
    retry_count: int = 0
    needs_manual_check: bool = False


# ─────────────────────────────────────────────────────────────────────────────
# LibreOfficeConverter
# ─────────────────────────────────────────────────────────────────────────────

class LibreOfficeConverter:
    """LibreOffice DOC→DOCX 转换器 (SRS V10.5 §3.7).

    使用 subprocess 启动 LibreOffice 进行无头转换。
    """

    # LibreOffice 最低版本要求 (§4.3 兼容)
    MIN_VERSION = (7, 6)

    # 重试配置 (§3.7 重试机制)
    RETRY_DELAY_SECONDS = 300  # 5分钟
    MAX_RETRIES = 1

    _PAT_PASSWORD = re.compile(r"password|protected|加密|密码保护", re.IGNORECASE)
    _PAT_MACRO = re.compile(r"macro|vba|vb.script|宏", re.IGNORECASE)
    _PAT_OLE = re.compile(r"ole.object|嵌入对象|excel.sheet|adobe.acrobat", re.IGNORECASE)
    _PAT_CORRUPT = re.compile(r"corrupt|damaged|结构损坏|无效|invalid", re.IGNORECASE)

    def __init__(
        self,
        libreoffice_path: Optional[Path] = None,
        timeout_seconds: int = 120,
    ):
        """初始化转换器。

        Args:
            libreoffice_path: LibreOffice 可执行文件路径，None 则自动探测。
            timeout_seconds: 转换超时时间（秒）。
        """
        self._soffice_path = libreoffice_path or self._probe_libreoffice()
        self._timeout = timeout_seconds
        self._validate_version()

    def _probe_libreoffice(self) -> Path:
        """探测系统中的 LibreOffice 可执行文件路径。"""
        candidates = [
            Path("/usr/bin/soffice"),
            Path("/usr/local/bin/soffice"),
            Path("/Applications/LibreOffice.app/Contents/MacOS/soffice"),
            Path("C:/Program Files/LibreOffice/program/soffice.exe"),
            Path("C:/Program Files (x86)/LibreOffice/program/soffice.exe"),
        ]

        for candidate in candidates:
            if candidate.exists():
                logger.debug("找到 LibreOffice: %s", candidate)
                return candidate

        for name in ["soffice", "libreoffice"]:
            try:
                result = shutil.which(name)
                if result:
                    logger.debug("通过 which 找到 LibreOffice: %s", result)
                    return Path(result)
            except Exception:
                pass

        raise LibreOfficeNotFoundError(
            "未找到 LibreOffice，请安装 LibreOffice 7.6+ 或指定 soffice 路径",
            details={"searched_paths": [str(c) for c in candidates]},
        )

    def _validate_version(self) -> None:
        """验证 LibreOffice 版本是否满足要求。"""
        try:
            version_str = self._run_version_check()
            version = self._parse_version(version_str)

            if version < self.MIN_VERSION:
                raise LibreOfficeNotFoundError(
                    f"LibreOffice 版本过低: {version}，需要 {self.MIN_VERSION[0]}.{self.MIN_VERSION[1]}+",
                    details={"found": version, "required": self.MIN_VERSION},
                )

            logger.info("LibreOffice 版本验证通过: %s", version_str)

        except LibreOfficeNotFoundError:
            raise
        except Exception as e:
            logger.warning("无法验证 LibreOffice 版本: %s", e)

    def _run_version_check(self) -> str:
        """运行 --version 检查。"""
        result = subprocess.run(
            [str(self._soffice_path), "--version"],
            capture_output=True,
            text=True,
            timeout=10,
        )
        return result.stdout.strip()

    @staticmethod
    def _parse_version(version_str: str) -> Tuple[int, int, int]:
        """解析版本字符串为 (major, minor, patch)."""
        match = re.search(r"(\d+)\.(\d+)\.(\d+)", version_str)
        if match:
            return (int(match.group(1)), int(match.group(2)), int(match.group(3)))
        return (0, 0, 0)

    def convert(self, input_path: Path, output_dir: Optional[Path] = None) -> ConversionResult:
        """将 DOC 转换为 DOCX (SRS V10.5 §3.7 F-15).

        Args:
            input_path: 输入 .doc 文件路径。
            output_dir: 输出目录，None 则在原文件同目录。

        Returns:
            ConversionResult。
        """
        logger.info("开始转换: %s", input_path)

        # 预检查：密码保护 (P0)
        check = self._preflight_check(input_path)
        if check is not None:
            return check

        output_dir = output_dir or input_path.parent
        output_dir.mkdir(parents=True, exist_ok=True)

        cmd = [
            str(self._soffice_path),
            "--headless",
            "--convert-to", "docx",
            "--outdir", str(output_dir),
            str(input_path),
        ]

        logger.debug("执行命令: %s", " ".join(cmd))

        try:
            result = subprocess.run(
                cmd,
                capture_output=True,
                text=True,
                timeout=self._timeout,
            )

            logger.debug("LibreOffice stdout: %s", result.stdout)
            if result.stderr:
                logger.debug("LibreOffice stderr: %s", result.stderr)

            error_priority, error_msg = self._classify_stderr(result.stderr, result.returncode)

            if error_priority is not None:
                return self._handle_priority_error(
                    input_path, output_dir, error_priority, error_msg, 0
                )

            output_path = output_dir / f"{input_path.stem}.docx"
            if not output_path.exists():
                return ConversionResult(
                    success=False,
                    output_path=None,
                    priority=ConversionPriority.P4_UNKNOWN,
                    error_message="转换后未找到输出文件",
                    needs_manual_check=True,
                )

            logger.info("转换成功: %s → %s", input_path, output_path)
            return ConversionResult(
                success=True,
                output_path=output_path,
                priority=None,
                error_message="",
            )

        except subprocess.TimeoutExpired:
            logger.error("转换超时: %s (timeout=%ds)", input_path, self._timeout)
            return ConversionResult(
                success=False,
                output_path=None,
                priority=ConversionPriority.P4_UNKNOWN,
                error_message=f"转换超时 ({self._timeout}s)",
                needs_manual_check=True,
            )

        except Exception as e:
            logger.exception("转换异常: %s", input_path)
            return ConversionResult(
                success=False,
                output_path=None,
                priority=ConversionPriority.P4_UNKNOWN,
                error_message=str(e),
                needs_manual_check=True,
            )

    def _preflight_check(self, input_path: Path) -> Optional[ConversionResult]:
        """预检查：检测 P0 密码保护等明显拒绝场景。"""
        try:
            import olefile
            ole = olefile.OleFileIO(str(input_path))
            if ole.encrypted:
                logger.warning("检测到密码保护文档 (P0): %s", input_path)
                return ConversionResult(
                    success=False,
                    output_path=None,
                    priority=ConversionPriority.P0_PASSWORD,
                    error_message="文档受密码保护，拒绝处理",
                )
            ole.close()
        except ImportError:
            logger.debug("olefile 未安装，跳过密码保护预检")
        except Exception:
            pass

        return None

    def _classify_stderr(
        self, stderr: str, returncode: int
    ) -> Tuple[Optional[ConversionPriority], str]:
        """根据 stderr 内容分类错误优先级。"""
        if self._PAT_PASSWORD.search(stderr):
            return ConversionPriority.P0_PASSWORD, "文档受密码保护"

        if self._PAT_CORRUPT.search(stderr) or returncode == 77:
            return ConversionPriority.P1_STRUCTURE, "文档结构损坏"

        if self._PAT_MACRO.search(stderr):
            return ConversionPriority.P2_MACRO, "宏/VBA问题"

        if self._PAT_OLE.search(stderr):
            return ConversionPriority.P3_OLE, "OLE对象问题"

        if returncode != 0 and stderr:
            return ConversionPriority.P4_UNKNOWN, f"未知错误: {stderr[:200]}"

        return None, ""

    def _handle_priority_error(
        self,
        input_path: Path,
        output_dir: Path,
        priority: ConversionPriority,
        message: str,
        retry_count: int,
    ) -> ConversionResult:
        """根据优先级处理错误 (P0-P4 分级策略)."""
        if priority == ConversionPriority.P0_PASSWORD:
            error_exc = PasswordProtectedError(
                f"不支持加密文档: {message}",
                details={"input": str(input_path)},
            )

        elif priority == ConversionPriority.P1_STRUCTURE:
            error_exc = DOCConversionError(
                f"文档损坏，无法转换: {message}",
                details={"priority": "P1", "input": str(input_path)},
            )

        elif priority == ConversionPriority.P2_MACRO:
            if retry_count < self.MAX_RETRIES:
                logger.info("尝试剥离宏后重试 (P2): %s", input_path)
                stripped = self._strip_macros(input_path)
                if stripped:
                    time.sleep(2)
                    retry_result = self.convert(input_path, output_dir)
                    retry_result.retry_count = retry_count + 1
                    return retry_result
            error_exc = MacroStripError(
                f"宏处理失败: {message}",
                details={"priority": "P2", "input": str(input_path)},
            )

        elif priority == ConversionPriority.P3_OLE:
            if retry_count < self.MAX_RETRIES:
                logger.info("尝试跳过 OLE 后重试 (P3): %s", input_path)
                result = self._convert_skip_ole(input_path, output_dir)
                if result.success:
                    return result
            error_exc = OLEObjectError(
                f"OLE对象问题: {message}",
                details={"priority": "P3", "input": str(input_path)},
            )

        else:
            error_exc = UnknownConversionError(
                f"转换失败: {message}",
                details={"priority": "P4", "input": str(input_path)},
            )

        logger.error("转换失败 [%s]: %s — %s", priority.name, input_path, message)
        return ConversionResult(
            success=False,
            output_path=None,
            priority=priority,
            error_message=str(error_exc),
            retry_count=retry_count,
            needs_manual_check=(priority == ConversionPriority.P4_UNKNOWN),
        )

    def _strip_macros(self, input_path: Path) -> bool:
        """尝试剥离宏。"""
        try:
            temp_path = input_path.with_suffix(input_path.suffix + ".tmp")
            with zipfile.ZipFile(input_path, "r") as zf_in:
                with zipfile.ZipFile(temp_path, "w", zipfile.ZIP_DEFLATED) as zf_out:
                    for item in zf_in.namelist():
                        if "vba" not in item.lower():
                            zf_out.writestr(item, zf_in.read(item))

            temp_path.replace(input_path)
            logger.info("宏剥离成功: %s", input_path)
            return True

        except Exception as e:
            logger.warning("宏剥离失败: %s — %s", input_path, e)
            return False

    def _convert_skip_ole(self, input_path: Path, output_dir: Path) -> ConversionResult:
        """尝试跳过 OLE 对象后转换。"""
        cmd = [
            str(self._soffice_path),
            "--headless",
            "--convert-to", "docx",
            "--infilter", "MS Word 97",
            "--outdir", str(output_dir),
            str(input_path),
        ]

        try:
            result = subprocess.run(
                cmd,
                capture_output=True,
                text=True,
                timeout=self._timeout,
            )
            output_path = output_dir / f"{input_path.stem}.docx"
            if output_path.exists():
                return ConversionResult(
                    success=True,
                    output_path=output_path,
                    priority=None,
                    error_message="",
                )
        except Exception as e:
            logger.warning("跳过 OLE 转换失败: %s", e)

        return ConversionResult(
            success=False,
            output_path=None,
            priority=ConversionPriority.P3_OLE,
            error_message="跳过 OLE 后转换仍失败",
        )


# ─────────────────────────────────────────────────────────────────────────────
# 顶层转换函数
# ─────────────────────────────────────────────────────────────────────────────

def convert_doc_to_docx(
    input_doc: Path,
    output_dir: Optional[Path] = None,
    timeout_seconds: int = 120,
) -> ConversionResult:
    """将 .doc 文件转换为 .docx (SRS V10.5 §3.7 F-15).

    自动探测 LibreOffice，失败时尝试备选方案 (unoconv, Pandoc)。
    """
    import zipfile

    logger.info("DOC→DOCX 转换请求: %s", input_doc)

    # 优先使用 LibreOffice
    try:
        converter = LibreOfficeConverter(timeout_seconds=timeout_seconds)
        return converter.convert(input_doc, output_dir)
    except LibreOfficeNotFoundError:
        logger.warning("LibreOffice 未找到，尝试 unoconv")
    except Exception as e:
        logger.error("LibreOffice 转换失败: %s", e)

    # 备选 2：unoconv
    try:
        return _convert_via_unoconv(input_doc, output_dir, timeout_seconds)
    except Exception as e:
        logger.warning("unoconv 转换失败: %s", e)

    # 备选 3：Pandoc
    try:
        return _convert_via_pandoc(input_doc, output_dir)
    except Exception as e:
        logger.error("Pandoc 转换也失败: %s", e)

    return ConversionResult(
        success=False,
        output_path=None,
        priority=ConversionPriority.P4_UNKNOWN,
        error_message="所有转换方案均失败（LibreOffice/unoconv/Pandoc）",
        needs_manual_check=True,
    )


def _convert_via_unoconv(
    input_doc: Path,
    output_dir: Optional[Path],
    timeout_seconds: int,
) -> ConversionResult:
    """通过 unoconv 转换 (备选方案 2)."""
    unoconv_path = shutil.which("unoconv")
    if not unoconv_path:
        raise FileNotFoundError("unoconv 未找到")

    output_dir = output_dir or input_doc.parent
    cmd = [
        unoconv_path,
        "-f", "docx",
        "-o", str(output_dir),
        str(input_doc),
    ]

    result = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout_seconds)
    output_path = output_dir / f"{input_doc.stem}.docx"

    return ConversionResult(
        success=result.returncode == 0 and output_path.exists(),
        output_path=output_path if output_path.exists() else None,
        priority=None if result.returncode == 0 else ConversionPriority.P4_UNKNOWN,
        error_message=result.stderr[:200] if result.returncode != 0 else "",
    )


def _convert_via_pandoc(input_doc: Path, output_dir: Optional[Path]) -> ConversionResult:
    """通过 Pandoc 转换 (备选方案 3 - 极端)."""
    pandoc_path = shutil.which("pandoc")
    if not pandoc_path:
        raise FileNotFoundError("pandoc 未找到")

    output_dir = output_dir or input_doc.parent
    output_path = output_dir / f"{input_doc.stem}.docx"

    cmd = [
        pandoc_path,
        str(input_doc),
        "-o", str(output_path),
        "--from", "doc",
        "--to", "docx",
    ]

    result = subprocess.run(cmd, capture_output=True, text=True, timeout=120)

    return ConversionResult(
        success=result.returncode == 0 and output_path.exists(),
        output_path=output_path if output_path.exists() else None,
        priority=None if result.returncode == 0 else ConversionPriority.P4_UNKNOWN,
        error_message=result.stderr[:200] if result.returncode != 0 else "",
    )
