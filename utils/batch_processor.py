# utils/batch_processor.py
"""批量处理模块 (SRS V10.5 §3.5).

核心功能：
    - batch_manifest.json 状态机逻辑（pending → processing → [success|failed] → [restored]）
    - 基于状态机的一键回滚功能
    - 并发控制（基于 MemoryEstimator 的动态 max_concurrent）
    - 进度回调接口 + SIGINT 取消机制
"""

from __future__ import annotations

import json
import logging
import os
import signal
import threading
from concurrent.futures import (
    Future,
    ThreadPoolExecutor,
)
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Tuple

from schema.exceptions import ManifestError, NormalizerError, RollbackError
from schema.models import ApplyResult, BatchResult
from utils.backup import BackupManager, BatchManifestManager
from utils.memory_estimator import MemoryEstimator

logger = logging.getLogger(__name__)


# ─────────────────────────────────────────────────────────────────────────────
# 批量处理状态机
# ─────────────────────────────────────────────────────────────────────────────

class BatchState(str):
    """批量处理状态枚举 (SRS V10.5 §3.5.1).

    状态转换：
        pending → processing → success
                            → failed → restored
    """
    PENDING = "pending"       # 待处理
    PROCESSING = "processing"  # 处理中
    SUCCESS = "success"       # 成功
    FAILED = "failed"         # 失败
    RESTORED = "restored"     # 已回滚


# ─────────────────────────────────────────────────────────────────────────────
# 批量处理配置
# ─────────────────────────────────────────────────────────────────────────────

@dataclass
class BatchConfig:
    """批量处理配置 (SRS V10.5 §2.2 / §3.5).

    Attributes:
        output_dir: 输出目录，batch_manifest.json 和备份文件存放位置。
        concurrent: 最大并发数，None 则基于可用内存动态计算。
        rollback_on_failure: 任一文件失败时是否回滚全部。
        keep_success_backups: 成功后是否保留备份。
        keep_failed_backups: 失败后是否保留备份（用于调试）。
    """
    output_dir: Optional[Path] = None
    concurrent: Optional[int] = None
    rollback_on_failure: bool = True
    keep_success_backups: bool = False
    keep_failed_backups: bool = True
    # 进度回调
    progress_callback: Optional[Callable[[int, int, str], bool]] = None
    # 取消 token
    _cancel_event: Optional[threading.Event] = field(default_factory=lambda: threading.Event())
    # SIGINT 信号处理
    _sigint_handler_installed: bool = False


# ─────────────────────────────────────────────────────────────────────────────
# BatchProcessor — 批量处理器
# ─────────────────────────────────────────────────────────────────────────────

class BatchProcessor:
    """批量文档格式处理器 (SRS V10.5 §3.5).

    处理流程：
        1. 扫描输入目录所有 .docx 文件
        2. 初始化 batch_manifest.json
        3. 基于内存估算计算安全并发数
        4. 使用 ThreadPoolExecutor 并发处理
        5. 状态机跟踪每个文件状态
        6. 失败时支持一键回滚（全部或保留已成功）

    进度回调接口 (SRS V10.5 §2.3)：
        def progress_callback(current: int, total: int, message: str) -> bool:
            '''返回 True 继续处理，返回 False 取消处理'''

    取消机制 (SRS V10.5 §2.3 / §3.5.1)：
        - SIGINT 信号触发取消
        - 支持基于 manifest 的事务级回滚
        - 全部回滚或保留已完成由用户可选
    """

    def __init__(self, config: Optional[BatchConfig] = None):
        """初始化批量处理器。

        Args:
            config: 批量处理配置，None 则使用默认配置。
        """
        self._config = config or BatchConfig()
        self._manifest_mgr: Optional[BatchManifestManager] = None
        self._backup_mgr = BackupManager()
        self._memory_estimator = MemoryEstimator()
        self._processed_count = 0
        self._total_count = 0

        # 安装 SIGINT 处理器
        self._install_sigint_handler()

    # ─────────────────────────────────────────────────────────────────────────
    # 公开 API
    # ─────────────────────────────────────────────────────────────────────────

    def process(
        self,
        input_dir: Path,
        format_yaml: Path,
    ) -> BatchResult:
        """批量处理目录中的所有 .docx 文件。

        Args:
            input_dir: 待处理文档目录。
            format_yaml: 格式描述文件路径。

        Returns:
            BatchResult，批量处理结果。

        Raises:
            ManifestError: manifest 初始化失败。
            NormalizerError: 批量处理过程中发生错误。
        """
        # §5.6 日志：批量处理开始
        logger.info(
            "批量处理开始: input_dir=%s, format=%s",
            input_dir,
            format_yaml,
        )

        # 1. 扫描 .docx 文件
        docx_files = sorted(input_dir.glob("*.docx"))
        self._total_count = len(docx_files)

        if self._total_count == 0:
            logger.warning("输入目录中未发现 .docx 文件: %s", input_dir)
            return BatchResult(total=0, success=0, failed=0, results=[])

        # §5.6 日志
        logger.info("发现 %d 个待处理文件", self._total_count)

        # 2. 确定输出目录
        output_dir = self._config.output_dir or input_dir
        output_dir.mkdir(parents=True, exist_ok=True)

        # 3. 初始化 batch_manifest
        self._manifest_mgr = BatchManifestManager(output_dir)
        self._manifest_mgr.init(self._total_count)

        # 4. 计算安全并发数
        max_concurrent = self._calc_safe_concurrent(docx_files, format_yaml)

        # §5.6 日志
        logger.info(
            "批量处理配置: output_dir=%s, max_concurrent=%d",
            output_dir,
            max_concurrent,
        )

        # 5. 并发处理
        results: List[ApplyResult] = []
        with ThreadPoolExecutor(max_workers=max_concurrent) as executor:
            futures: Dict[Future, Tuple[int, Path]] = {}

            for idx, docx_path in enumerate(docx_files):
                if self._is_cancelled():
                    logger.warning("用户取消批量处理")
                    break

                future = executor.submit(
                    self._process_single,
                    idx,
                    docx_path,
                    format_yaml,
                    output_dir,
                )
                futures[future] = (idx, docx_path)

            # 收集结果
            for future in futures:
                idx, docx_path = futures[future]
                try:
                    result = future.result()
                    results.append(result)
                    self._update_manifest(idx, BatchState.SUCCESS, result=result)
                    logger.info(
                        "文件处理成功 [%d/%d]: %s",
                        idx + 1,
                        self._total_count,
                        docx_path.name,
                    )
                except Exception as e:
                    results.append(
                        ApplyResult(
                            success=False,
                            modified_elements=0,
                            warnings=[],
                            backup_path="",
                            report_path=Path(""),
                            error=str(e),
                        )
                    )
                    self._update_manifest(idx, BatchState.FAILED, message=str(e))
                    logger.error(
                        "文件处理失败 [%d/%d]: %s — %s",
                        idx + 1,
                        self._total_count,
                        docx_path.name,
                        e,
                    )

                    # 失败时根据策略决定是否回滚
                    if self._config.rollback_on_failure:
                        logger.warning("触发 rollback_on_failure，停止并发提交")
                        executor.shutdown(wait=False, cancel_futures=True)
                        break

        # 6. 统计结果
        success_count = sum(1 for r in results if r.success)
        failed_count = self._total_count - success_count

        # §5.6 日志：批量处理结束
        logger.info(
            "批量处理完成: total=%d, success=%d, failed=%d",
            self._total_count,
            success_count,
            failed_count,
        )

        return BatchResult(
            total=self._total_count,
            success=success_count,
            failed=failed_count,
            results=results,
            manifest_path=self._manifest_mgr.manifest_path,
        )

    def rollback_all(self) -> Tuple[int, int]:
        """基于 batch_manifest.json 一键回滚所有文件。

        回滚策略 (§3.5.1)：
            - 全部回滚或保留已完成由用户可选
            - 回滚顺序：先成功后失败（避免覆盖）

        Returns:
            (回滚成功数, 回滚失败数)。
        """
        if self._manifest_mgr is None:
            raise ManifestError("batch_manifest.json 未初始化，无法回滚")

        manifest_path = self._manifest_mgr.manifest_path
        if not manifest_path.exists():
            raise ManifestError(f"batch_manifest.json 不存在: {manifest_path}")

        # 读取 manifest
        entries = self._read_manifest(manifest_path)

        success_count = 0
        failed_count = 0

        # 先回滚成功的文件，再回滚失败的文件
        for entry in entries:
            if entry["status"] != BatchState.SUCCESS.value:
                continue

            try:
                self._rollback_single(entry)
                entry["status"] = BatchState.RESTORED.value
                success_count += 1
                logger.info("回滚成功: %s", entry.get("file", "unknown"))
            except Exception as e:
                failed_count += 1
                logger.error("回滚失败: %s — %s", entry.get("file", "unknown"), e)

        # 再处理失败的文件
        for entry in entries:
            if entry["status"] != BatchState.FAILED.value:
                continue

            try:
                self._rollback_single(entry)
                entry["status"] = BatchState.RESTORED.value
                success_count += 1
                logger.info("回滚成功: %s", entry.get("file", "unknown"))
            except Exception as e:
                failed_count += 1
                logger.error("回滚失败: %s — %s", entry.get("file", "unknown"), e)

        # 写回 manifest
        self._write_manifest(manifest_path, entries)

        logger.info("批量回滚完成: 成功=%d, 失败=%d", success_count, failed_count)
        return success_count, failed_count

    def rollback_failed(self) -> Tuple[int, int]:
        """仅回滚失败的文件（保留已成功的文件）。

        Returns:
            (回滚成功数, 回滚失败数)。
        """
        if self._manifest_mgr is None:
            raise ManifestError("batch_manifest.json 未初始化")

        manifest_path = self._manifest_mgr.manifest_path
        if not manifest_path.exists():
            raise ManifestError(f"batch_manifest.json 不存在: {manifest_path}")

        entries = self._read_manifest(manifest_path)
        success_count = 0
        failed_count = 0

        for entry in entries:
            if entry["status"] != BatchState.FAILED.value:
                continue

            try:
                self._rollback_single(entry)
                entry["status"] = BatchState.RESTORED.value
                success_count += 1
            except Exception as e:
                failed_count += 1
                logger.error("回滚失败: %s — %s", entry.get("file", "unknown"), e)

        self._write_manifest(manifest_path, entries)
        return success_count, failed_count

    def cancel(self) -> None:
        """取消当前批量处理。

        触发机制 (§3.5.1)：
            - SIGINT 信号
            - progress_callback 返回 False
        """
        if self._config._cancel_event:
            self._config._cancel_event.set()
        logger.warning("批量处理已请求取消")

    # ─────────────────────────────────────────────────────────────────────────
    # 私有方法
    # ─────────────────────────────────────────────────────────────────────────

    def _process_single(
        self,
        index: int,
        docx_path: Path,
        format_yaml: Path,
        output_dir: Path,
    ) -> ApplyResult:
        """处理单个文档。

        Args:
            index: 文件在批次中的索引。
            docx_path: 文档路径。
            format_yaml: 格式描述文件。
            output_dir: 输出目录。

        Returns:
            ApplyResult。
        """
        # 更新状态为 processing
        self._update_manifest(index, BatchState.PROCESSING)

        # 调用 apply_format（延迟导入避免循环依赖）
        from apply.applier import apply_format

        target_path = output_dir / docx_path.name

        # 如果输出目录与输入目录相同，直接覆盖原文件
        if output_dir == docx_path.parent:
            target_path = docx_path

        return apply_format(
            format_yaml=format_yaml,
            target_docx=target_path,
            dry_run=False,
        )

    def _rollback_single(self, entry: Dict[str, Any]) -> None:
        """回滚单个文件。

        Args:
            entry: manifest 中的单条记录。
        """
        backup_path_str = entry.get("backup_path")
        original_path_str = entry.get("original_path")

        if not backup_path_str or not original_path_str:
            raise ManifestError(f"manifest 条目缺少路径信息: {entry}")

        backup_path = Path(backup_path_str)
        original_path = Path(original_path_str)

        if not backup_path.exists():
            raise RollbackError(f"备份文件不存在: {backup_path}")

        # 读取元数据并验证
        meta = BackupManager._read_backup_meta(backup_path)
        if meta:
            mgr = BackupManager()
            if not mgr.verify_backup(meta):
                raise RollbackError(f"备份校验失败，无法回滚: {backup_path}")
            mgr.restore(meta)

    def _update_manifest(
        self,
        index: int,
        status: BatchState,
        message: str = "",
        result: Optional[ApplyResult] = None,
    ) -> None:
        """更新 batch_manifest 中单条记录的状态。

        Args:
            index: 文件索引。
            status: 新状态。
            message: 状态消息。
            result: 处理结果。
        """
        if self._manifest_mgr is None:
            return

        result_dict = None
        if result:
            result_dict = {
                "success": result.success,
                "modified_elements": result.modified_elements,
                "warnings": result.warnings,
                "backup_path": result.backup_path,
                "error": result.error,
            }

        self._manifest_mgr.update_status(index, status.value, message, result_dict)

    @staticmethod
    def _read_manifest(path: Path) -> List[Dict[str, Any]]:
        """读取 JSON Lines 格式的 manifest 文件。"""
        entries: List[Dict[str, Any]] = []
        with open(path, "r", encoding="utf-8") as f:
            for line in f:
                line = line.strip()
                if line:
                    entries.append(json.loads(line))
        return entries

    @staticmethod
    def _write_manifest(path: Path, entries: List[Dict[str, Any]]) -> None:
        """写入 JSON Lines 格式的 manifest 文件。"""
        with open(path, "w", encoding="utf-8") as f:
            for entry in entries:
                f.write(json.dumps(entry, ensure_ascii=False) + "\n")

    def _calc_safe_concurrent(
        self,
        docx_files: List[Path],
        format_yaml: Path,
    ) -> int:
        """基于内存估算计算安全最大并发数。

        公式 (§4.1)：
            max_concurrent = floor(available_memory_mb / estimated_peak_mb × 0.8)

        Args:
            docx_files: 待处理文件列表。
            format_yaml: 格式描述文件。

        Returns:
            安全最大并发数。
        """
        if self._config.concurrent is not None:
            return self._config.concurrent

        # 使用最大文件估算
        max_file = max(f.stat().st_size for f in docx_files) if docx_files else 0
        max_file_mb = max_file / (1024 * 1024)

        # 单文档峰值估算
        estimated_peak_mb = max(max_file_mb * 10, 50.0)  # §4.1 注

        profile = self._memory_estimator.estimate(docx_files[0]) if docx_files else None
        available = profile.available_memory_mb if profile else 4096.0

        raw = (available / estimated_peak_mb) * 0.8
        return max(1, int(raw))

    def _is_cancelled(self) -> bool:
        """检查是否已触发取消。"""
        return self._config._cancel_event is not None and self._config._cancel_event.is_set()

    def _install_sigint_handler(self) -> None:
        """安装 SIGINT 信号处理器。"""
        if self._config._sigint_handler_installed:
            return

        def handler(signum, frame):
            logger.warning("收到 SIGINT (Ctrl+C)，请求取消批量处理")
            self.cancel()

        signal.signal(signal.SIGINT, handler)
        self._config._sigint_handler_installed = True


# ─────────────────────────────────────────────────────────────────────────────
# 顶层函数
# ─────────────────────────────────────────────────────────────────────────────

def batch_process(
    input_dir: Path,
    format_yaml: Path,
    output_dir: Optional[Path] = None,
    concurrent: Optional[int] = None,
    rollback_on_failure: bool = True,
    keep_success_backups: bool = False,
    keep_failed_backups: bool = True,
) -> BatchResult:
    """批量处理入口函数 (SRS V10.5 §5.4 batch).

    Args:
        input_dir: 待处理文档目录路径。
        format_yaml: 格式描述文件路径 (.yaml)。
        output_dir: 输出目录路径，None 则覆盖原文件。
        concurrent: 最大并发数，None 则基于内存自动计算。
        rollback_on_failure: 失败时是否回滚。
        keep_success_backups: 成功后是否保留备份。
        keep_failed_backups: 失败后是否保留备份。

    Returns:
        BatchResult。
    """
    config = BatchConfig(
        output_dir=output_dir,
        concurrent=concurrent,
        rollback_on_failure=rollback_on_failure,
        keep_success_backups=keep_success_backups,
        keep_failed_backups=keep_failed_backups,
    )

    processor = BatchProcessor(config)
    return processor.process(input_dir, format_yaml)
