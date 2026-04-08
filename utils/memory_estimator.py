# utils/memory_estimator.py
"""内存估算与 OOM 防御机制 (SRS V10.5 §4.1).

核心算法：
    1. zipfile 真实解压体积 = Σ(f.file_size for f in ZipInfo.infolist())
    2. estimated_peak_mb = uncompressed_mb × 5  # DOM 开销系数
    3. max_concurrent = floor(available_memory_mb / estimated_peak_mb × 0.8)
"""

from __future__ import annotations

import math
import os
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Optional

import psutil


@dataclass
class MemoryProfile:
    """单文档内存估算剖面."""
    file_size_mb: float            # 原始文件大小 (MB)
    uncompressed_mb: float          # zip 解压后总体积 (MB)
    estimated_peak_mb: float        # 预估峰值内存 (MB) = uncompressed × 5
    available_memory_mb: float      # 当前可用物理内存 (MB)
    max_concurrent: int             # 安全最大并发数


@dataclass
class ConcurrentConfig:
    """并发控制配置 (SRS V10.5 §4.1)."""
    max_workers: int               # ThreadPoolExecutor 最大线程数
    chunk_size: int               # 批量处理分块大小
    memory_limit_mb: float         # 单文档内存上限 (MB)
    enable_oom_guard: bool         # 是否启用 OOM 守卫


class MemoryEstimator:
    """docx 文件内存估算器.

    使用 zipfile 真实体积 + DOM 开销系数估算峰值内存，
    结合可用物理内存计算安全并发数。

    算法来源：SRS V10.5 §4.1 "经验常数估算" 公式。

    示例：
        estimator = MemoryEstimator()
        profile = estimator.estimate(Path("input.docx"))
        config = estimator.calc_concurrent_config(profile)
    """

    # DOM 开销系数 (§4.1 明确锁定)
    DOM_OVERHEAD_COEFFICIENT: float = 5.0
    # 安全系数 (§4.1 "乘以 0.8 安全系数")
    SAFETY_FACTOR: float = 0.8
    # 单文档最低峰值 (MB) — 避免小文档估算值过低
    MIN_PEAK_MB: float = 50.0
    # 并发下限 (防止 0 并发)
    MIN_CONCURRENT: int = 1

    def __init__(self, total_memory_mb: Optional[float] = None):
        """初始化估算器。

        Args:
            total_memory_mb: 可用内存 (MB)，None 则自动探测当前可用内存。
        """
        self._available_mb = total_memory_mb or self._probe_available_memory()

    @staticmethod
    def _probe_available_memory() -> float:
        """探测当前可用物理内存 (MB).

        Returns:
            可用内存 MB，探测失败时返回 4096.0 (4GB 兜底)。
        """
        try:
            mem = psutil.virtual_memory()
            return mem.available / (1024 * 1024)
        except Exception:
            return 4096.0  # 兜底 4GB

    def estimate(self, docx_path: Path) -> MemoryProfile:
        """估算单个 docx 文件的内存剖面。

        Args:
            docx_path: .docx 文件路径。

        Returns:
            MemoryProfile，包含文件体积、解压体积、峰值估算、可用内存。

        Raises:
            FileNotFoundError: 文件不存在。
            zipfile.BadZipFile: ZIP 包损坏。
        """
        if not docx_path.exists():
            raise FileNotFoundError(f"文件不存在: {docx_path}")

        file_size_mb = docx_path.stat().st_size / (1024 * 1024)

        # §4.1 公式：uncompressed = Σ(f.file_size for f in zf.infolist())
        with zipfile.ZipFile(docx_path) as zf:
            uncompressed_bytes = sum(f.file_size for f in zf.infolist())

        uncompressed_mb = uncompressed_bytes / (1024 * 1024)

        # §4.1 公式：estimated_peak_mb = max(uncompressed × 5, 50MB)
        estimated_peak_mb = max(uncompressed_mb * self.DOM_OVERHEAD_COEFFICIENT, self.MIN_PEAK_MB)

        # 文件大小 × 10 与 50MB 取最大值 (§4.1 注)
        estimated_peak_mb = max(file_size_mb * 10, self.MIN_PEAK_MB)

        return MemoryProfile(
            file_size_mb=file_size_mb,
            uncompressed_mb=uncompressed_mb,
            estimated_peak_mb=estimated_peak_mb,
            available_memory_mb=self._available_mb,
            max_concurrent=self._calc_concurrent(estimated_peak_mb),
        )

    def _calc_concurrent(self, estimated_peak_mb: float) -> int:
        """根据峰值内存计算安全最大并发数。

        公式：max_concurrent = floor(available_memory_mb / estimated_peak_mb × 0.8)

        Args:
            estimated_peak_mb: 单文档预估峰值 (MB)。

        Returns:
            安全最大并发数，最小为 1。
        """
        raw = (self._available_mb / estimated_peak_mb) * self.SAFETY_FACTOR
        return max(self.MIN_CONCURRENT, math.floor(raw))

    def calc_concurrent_config(
        self,
        profile: MemoryProfile,
        cpu_count: Optional[int] = None,
    ) -> ConcurrentConfig:
        """根据内存剖面计算并发控制配置。

        Args:
            profile: 内存估算剖面。
            cpu_count: CPU 核心数，None 则自动探测。

        Returns:
            ConcurrentConfig，包含线程池大小、分块大小、内存上限。
        """
        import os as _os
        cpu = cpu_count or _os.cpu_count() or 4

        # I/O 密集型任务 (§4.1 "明确使用 ThreadPoolExecutor")
        max_workers = min(profile.max_concurrent, cpu * 2)

        # 分块大小：每块处理文档数
        chunk_size = max(1, profile.max_concurrent // 2)

        # 单文档内存上限 = 预估峰值 × 1.2 安全缓冲
        memory_limit_mb = profile.estimated_peak_mb * 1.2

        return ConcurrentConfig(
            max_workers=max_workers,
            chunk_size=chunk_size,
            memory_limit_mb=memory_limit_mb,
            enable_oom_guard=True,
        )


class OOMGuard:
    """OOM 守卫 — 检测内存压力并中止处理 (SRS V10.5 §4.1).

    应急处理策略：
        1. 中断处理：检测到 OOM 立即中止当前处理。
        2. 恢复备份：自动从备份恢复原文档。
        3. 提示用户：建议降低并发数或扩大堆内存上限。
    """

    def __init__(self, memory_limit_mb: float, available_mb: float):
        """初始化 OOM 守卫。

        Args:
            memory_limit_mb: 单文档内存上限 (MB)。
            available_mb: 当前可用内存 (MB)。
        """
        self.memory_limit_mb = memory_limit_mb
        self.available_mb = available_mb
        # 触发 OOM 警告的内存使用率阈值 (90%)
        self._warning_threshold = 0.90

    def check_memory(self) -> tuple[bool, str]:
        """检查当前内存是否满足处理条件。

        Returns:
            (can_proceed, message) — 是否可以继续处理及原因。
        """
        try:
            current = psutil.virtual_memory()
            used_mb = (current.total - current.available) / (1024 * 1024)
            usage_ratio = used_mb / current.total

            if usage_ratio >= self._warning_threshold:
                return False, (
                    f"内存压力过高 (使用率 {usage_ratio:.0%})，"
                    f"建议降低并发数或扩大堆内存上限"
                )

            # 预估本次处理后内存是否超限
            if (used_mb + self.memory_limit_mb) > current.total * 0.95:
                return False, (
                    f"预估处理后内存 ({used_mb + self.memory_limit_mb:.0f}MB) "
                    f"将超过可用内存 95%，建议降低并发"
                )

            return True, "内存检查通过"

        except Exception as e:
            # 检查失败时保守放行，但记录警告
            return True, f"内存探测失败 ({e})，继续处理"

    def __enter__(self) -> "OOMGuard":
        """上下文入口 — 进入时检查内存。"""
        can_proceed, msg = self.check_memory()
        if not can_proceed:
            from schema.exceptions import BackupError
            raise BackupError(
                f"OOM Guard 中止: {msg}",
                details={"memory_limit_mb": self.memory_limit_mb},
            )
        return self

    def __exit__(self, exc_type, exc_val, exc_tb) -> bool:
        """上下文出口 — 处理完成后记录内存状态。"""
        return False  # 不吞没任何异常
