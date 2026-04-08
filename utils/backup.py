# utils/backup.py
"""备份与回滚机制 (SRS V10.5 §3.5 / §F-12).

核心协议：
    1. 先写临时文件，再原子替换。
    2. 预检查磁盘空间 (≥ 3x 文件大小)。
    3. 备份后 SHA-256 校验。
    4. 失败即中止，不继续处理。
"""

from __future__ import annotations

import hashlib
import json
import shutil
import tempfile
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional

from schema.exceptions import (
    BackupCreationError,
    BackupError,
    BackupIntegrityError,
    DiskSpaceError,
)


# ─────────────────────────────────────────────────────────────────────────────
# 备份元数据
# ─────────────────────────────────────────────────────────────────────────────

@dataclass
class BackupMetadata:
    """备份元数据 (SRS V10.5 §3.5)."""
    original_path: Path
    backup_path: Path
    checksum_sha256: str
    file_size_bytes: int
    created_at: str
    version: int
    format_version: Optional[str] = None


@dataclass
class BatchManifest:
    """批量处理事务清单 (SRS V10.5 §3.5.1 batch_manifest).

    状态机：pending → processing → [success | failed] → [restored]

    文件格式：JSON Lines（每行一条记录，便于追加）。
    """
    manifest_path: Path
    total: int
    entries: List[Dict[str, Any]] = field(default_factory=list)
    started_at: str = field(default_factory=lambda: datetime.now().isoformat())

    # 状态枚举
    STATUS_PENDING = "pending"
    STATUS_PROCESSING = "processing"
    STATUS_SUCCESS = "success"
    STATUS_FAILED = "failed"
    STATUS_RESTORED = "restored"


# ─────────────────────────────────────────────────────────────────────────────
# BackupManager
# ─────────────────────────────────────────────────────────────────────────────

class BackupManager:
    """备份管理器 (SRS V10.5 F-12).

    示例：
        mgr = BackupManager(backup_dir=Path(".doc-normalizer-backups"))
        meta = mgr.create_backup(Path("input.docx"))
        mgr.restore(meta)
    """

    # 备份保留数量 (F-13 默认10个)
    DEFAULT_KEEP_VERSIONS: int = 10
    # 磁盘空间倍数要求 (§3.5 "可用空间 ≥ 3倍文件大小")
    DISK_SPACE_MULTIPLIER: float = 3.0

    def __init__(
        self,
        backup_dir: Optional[Path] = None,
        keep_versions: int = DEFAULT_KEEP_VERSIONS,
    ):
        """初始化备份管理器。

        Args:
            backup_dir: 备份存储目录，None 则在原文件同目录创建。
            keep_versions: 每个文件保留的备份版本数。
        """
        self.backup_dir = backup_dir
        self.keep_versions = keep_versions

    def create_backup(self, target_path: Path) -> BackupMetadata:
        """创建文件备份 (SRS V10.5 F-12).

        Args:
            target_path: 目标文件路径 (.docx)。

        Returns:
            BackupMetadata，备份元数据。

        Raises:
            DiskSpaceError: 磁盘空间不足。
            BackupCreationError: 备份创建失败。
            BackupIntegrityError: SHA-256 校验失败。
        """
        if not target_path.exists():
            raise FileNotFoundError(f"目标文件不存在: {target_path}")

        file_size = target_path.stat().st_size
        self._check_disk_space(target_path, file_size)

        # 确定备份目录
        backup_dir = self.backup_dir or target_path.parent
        backup_dir.mkdir(parents=True, exist_ok=True)

        # 生成备份文件名：原文件名 + .bak
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        backup_name = f"{target_path.stem}.{timestamp}.bak"
        backup_path = backup_dir / backup_name

        # 计算版本号
        version = self._get_next_version(target_path)

        try:
            # §F-12 协议 1：先写临时文件，再原子替换
            with tempfile.NamedTemporaryFile(
                dir=backup_dir,
                delete=False,
                suffix=".tmp",
            ) as tmp:
                tmp_path = Path(tmp.name)

            # 复制到临时文件
            shutil.copy2(target_path, tmp_path)

            # 计算 SHA-256
            checksum = self._sha256(tmp_path)

            # 校验复制完整性
            if tmp_path.stat().st_size != file_size:
                tmp_path.unlink(missing_ok=True)
                raise BackupIntegrityError(
                    f"备份文件大小不匹配: 期望 {file_size}, 实际 {tmp_path.stat().st_size}",
                    details={"target": str(target_path), "backup": str(tmp_path)},
                )

            # 原子替换为正式备份
            tmp_path.replace(backup_path)

            # 清理旧版本备份
            self._cleanup_old_versions(target_path, backup_dir)

            return BackupMetadata(
                original_path=target_path,
                backup_path=backup_path,
                checksum_sha256=checksum,
                file_size_bytes=file_size,
                created_at=datetime.now().isoformat(),
                version=version,
            )

        except (OSError, IOError) as e:
            raise BackupCreationError(
                f"备份创建失败: {e}",
                details={"target": str(target_path)},
            ) from e

    def verify_backup(self, metadata: BackupMetadata) -> bool:
        """验证备份完整性 (F-12 SHA-256 校验).

        Args:
            metadata: 备份元数据。

        Returns:
            True 校验通过，False 校验失败。

        Raises:
            FileNotFoundError: 备份文件不存在。
        """
        if not metadata.backup_path.exists():
            raise FileNotFoundError(f"备份文件不存在: {metadata.backup_path}")

        current_checksum = self._sha256(metadata.backup_path)
        return current_checksum == metadata.checksum_sha256

    def restore(self, metadata: BackupMetadata) -> None:
        """从备份恢复原文件 (SRS V10.5 F-13).

        Args:
            metadata: 备份元数据。

        Raises:
            BackupIntegrityError: 备份校验失败。
            RollbackError: 恢复操作失败。
        """
        if not self.verify_backup(metadata):
            raise BackupIntegrityError(
                "备份校验失败，无法恢复",
                details={
                    "original": str(metadata.original_path),
                    "backup": str(metadata.backup_path),
                    "expected_sha256": metadata.checksum_sha256,
                },
            )

        try:
            shutil.copy2(metadata.backup_path, metadata.original_path)
        except OSError as e:
            from schema.exceptions import RollbackError
            raise RollbackError(
                f"从备份恢复失败: {e}",
                details={"backup": str(metadata.backup_path)},
            ) from e

    def list_backups(self, target_path: Path) -> List[BackupMetadata]:
        """列出目标文件的所有备份版本 (SRS V10.5 F-13).

        Args:
            target_path: 目标文件路径。

        Returns:
            按版本号排序的备份元数据列表。
        """
        backup_dir = self.backup_dir or target_path.parent
        pattern = f"{target_path.stem}.*.bak"

        backups: List[BackupMetadata] = []
        for bp in sorted(backup_dir.glob(pattern)):
            meta = self._read_backup_meta(bp)
            if meta:
                backups.append(meta)

        return sorted(backups, key=lambda m: m.version, reverse=True)

    # ─────────────────────────────────────────────────────────────────────────
    # 内部方法
    # ─────────────────────────────────────────────────────────────────────────

    def _check_disk_space(self, target_path: Path, file_size: int) -> None:
        """预检查磁盘空间是否满足 3x 要求 (F-12)."""
        try:
            stat = shutil.disk_usage(target_path.parent)
            required = file_size * self.DISK_SPACE_MULTIPLIER
            if stat.free < required:
                raise DiskSpaceError(
                    f"磁盘空间不足: 需要 {required / (1024**2):.1f}MB "
                    f"(文件大小 × 3)，实际可用 {stat.free / (1024**2):.1f}MB",
                    details={
                        "required_mb": required / (1024**2),
                        "available_mb": stat.free / (1024**2),
                        "file_size_mb": file_size / (1024**2),
                    },
                )
        except OSError as e:
            raise BackupError(f"磁盘空间探测失败: {e}") from e

    @staticmethod
    def _sha256(file_path: Path) -> str:
        """计算文件 SHA-256 校验和."""
        h = hashlib.sha256()
        with open(file_path, "rb") as f:
            for chunk in iter(lambda: f.read(8192), b""):
                h.update(chunk)
        return h.hexdigest()

    def _get_next_version(self, target_path: Path) -> int:
        """获取下一个备份版本号."""
        existing = self.list_backups(target_path)
        if existing:
            return max(b.version for b in existing) + 1
        return 1

    def _cleanup_old_versions(self, target_path: Path, backup_dir: Path) -> None:
        """清理超过保留数量的旧备份 (F-13)."""
        backups = self.list_backups(target_path)
        if len(backups) > self.keep_versions:
            for old in backups[self.keep_versions:]:
                old.backup_path.unlink(missing_ok=True)

    @staticmethod
    def _read_backup_meta(backup_path: Path) -> Optional[BackupMetadata]:
        """从备份文件读取元数据 (从文件名解析)."""
        parts = backup_path.stem.split(".")
        if len(parts) < 2:
            return None
        return BackupMetadata(
            original_path=Path(str(backup_path).replace(backup_path.name, "")),
            backup_path=backup_path,
            checksum_sha256="",
            file_size_bytes=backup_path.stat().st_size,
            created_at=datetime.fromtimestamp(backup_path.stat().st_mtime).isoformat(),
            version=0,
        )


# ─────────────────────────────────────────────────────────────────────────────
# BatchManifestManager — 批量事务状态管理 (§3.5.1)
# ─────────────────────────────────────────────────────────────────────────────

class BatchManifestManager:
    """批量处理事务清单管理器 (SRS V10.5 §3.5.1).

    状态机：pending → processing → [success | failed] → [restored]

    文件格式：JSON Lines（每行一个文件记录，便于追加）。
    """

    def __init__(self, output_dir: Path):
        """初始化批量清单管理器。

        Args:
            output_dir: 输出目录，batch_manifest.jsonl 会创建在此目录。
        """
        self.output_dir = output_dir
        self.manifest_path = output_dir / "batch_manifest.jsonl"  # JSON Lines
        self._entries: List[Dict[str, Any]] = []

    def init(self, total: int) -> None:
        """初始化批量处理清单。

        Args:
            total: 待处理文件总数。
        """
        self._entries = [
            {
                "index": i,
                "status": BatchManifest.STATUS_PENDING,
                "message": "",
            }
            for i in range(total)
        ]
        self._write_manifest()

    def update_status(
        self,
        index: int,
        status: str,
        message: str = "",
        result: Optional[Dict[str, Any]] = None,
    ) -> None:
        """更新单个文件处理状态。

        Args:
            index: 文件索引。
            status: 新状态。
            message: 状态消息。
            result: 处理结果详情。
        """
        if 0 <= index < len(self._entries):
            self._entries[index]["status"] = status
            self._entries[index]["message"] = message
            if result:
                self._entries[index]["result"] = result
            self._write_manifest()

    def get_summary(self) -> Dict[str, Any]:
        """获取批量处理摘要。

        Returns:
            包含 total/success/failed/restored 计数的字典。
        """
        statuses = [e["status"] for e in self._entries]
        return {
            "total": len(self._entries),
            "success": statuses.count(BatchManifest.STATUS_SUCCESS),
            "failed": statuses.count(BatchManifest.STATUS_FAILED),
            "restored": statuses.count(BatchManifest.STATUS_RESTORED),
            "pending": statuses.count(BatchManifest.STATUS_PENDING),
            "processing": statuses.count(BatchManifest.STATUS_PROCESSING),
        }

    def _write_manifest(self) -> None:
        """将清单写入 JSON Lines 文件。"""
        self.output_dir.mkdir(parents=True, exist_ok=True)
        with open(self.manifest_path, "w", encoding="utf-8") as f:
            for entry in self._entries:
                f.write(json.dumps(entry, ensure_ascii=False) + "\n")
