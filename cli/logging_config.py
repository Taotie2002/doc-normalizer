# cli/logging_config.py
"""日志配置 (SRS V10.5 §5.6).

日志规范：
    - 级别：DEBUG / INFO / WARNING / ERROR
    - 格式：[时间] [级别] [模块] 消息
    - 关键节点必须记录：
        • 抽取/应用/差异分析开始与结束
        • 备份与回滚操作
        • 错误与异常
        • 批量处理进度
"""

from __future__ import annotations

import logging
import sys
from datetime import datetime
from pathlib import Path
from typing import Optional


# ─────────────────────────────────────────────────────────────────────────────
# 日志格式
# ─────────────────────────────────────────────────────────────────────────────

LOG_FORMAT = "%(asctime)s [%(levelname)s] [%(name)s] %(message)s"
LOG_DATE_FORMAT = "%Y-%m-%d %H:%M:%S"


# ─────────────────────────────────────────────────────────────────────────────
# 日志级别映射
# ─────────────────────────────────────────────────────────────────────────────

class LogLevel:
    """日志级别枚举."""
    DEBUG = "debug"
    INFO = "info"
    WARNING = "warning"
    ERROR = "error"


# ─────────────────────────────────────────────────────────────────────────────
# LoggingConfig
# ─────────────────────────────────────────────────────────────────────────────

class LoggingConfig:
    """doc-normalizer 日志配置器.

    支持：
        - 控制台输出（使用 rich 高亮）
        - 文件输出（可选）
        - 动态级别调整

    示例：
        LoggingConfig.setup(level=LogLevel.INFO, log_file=Path("doc-normalizer.log"))
    """

    _configured = False

    @classmethod
    def setup(
        cls,
        level: str = LogLevel.INFO,
        log_file: Optional[Path] = None,
        quiet: bool = False,
        verbose: bool = False,
    ) -> None:
        """配置全局日志。

        Args:
            level: 日志级别 (debug | info | warning | error)。
            log_file: 日志文件路径，None 则仅输出到控制台。
            quiet: True 则仅输出 ERROR 及以上。
            verbose: True 则输出 DEBUG 及以上。
        """
        if cls._configured:
            return

        # 确定最终级别
        if quiet:
            effective_level = logging.ERROR
        elif verbose:
            effective_level = logging.DEBUG
        else:
            level_map = {
                LogLevel.DEBUG: logging.DEBUG,
                LogLevel.INFO: logging.INFO,
                LogLevel.WARNING: logging.WARNING,
                LogLevel.ERROR: logging.ERROR,
            }
            effective_level = level_map.get(level, logging.INFO)

        # 配置根 logger
        root_logger = logging.getLogger()
        root_logger.setLevel(effective_level)

        # 清除现有 handlers
        root_logger.handlers.clear()

        # 控制台 handler
        console_handler = cls._create_console_handler(effective_level)
        root_logger.addHandler(console_handler)

        # 文件 handler（可选）
        if log_file:
            file_handler = cls._create_file_handler(log_file, effective_level)
            root_logger.addHandler(file_handler)

        # 设置第三方库日志为 WARNING
        logging.getLogger("python_docx").setLevel(logging.WARNING)
        logging.getLogger("lxml").setLevel(logging.WARNING)

        cls._configured = True

    @staticmethod
    def _create_console_handler(level: int) -> logging.Handler:
        """创建控制台 handler。"""
        handler = logging.StreamHandler(sys.stderr)
        handler.setLevel(level)
        formatter = logging.Formatter(LOG_FORMAT, LOG_DATE_FORMAT)
        handler.setFormatter(formatter)
        return handler

    @staticmethod
    def _create_file_handler(log_file: Path, level: int) -> logging.Handler:
        """创建文件 handler。"""
        log_file.parent.mkdir(parents=True, exist_ok=True)
        handler = logging.FileHandler(log_file, encoding="utf-8")
        handler.setLevel(level)
        formatter = logging.Formatter(LOG_FORMAT, LOG_DATE_FORMAT)
        handler.setFormatter(formatter)
        return handler


# ─────────────────────────────────────────────────────────────────────────────
# 关键节点日志装饰器
# ─────────────────────────────────────────────────────────────────────────────

def log_operation(operation: str):
    """记录操作开始/结束的装饰器。

    用法：
        @log_operation("抽取格式")
        def my_extract():
            ...

    输出：
        [INFO] [extractor] === 开始: 抽取格式 ===
        ... (操作)
        [INFO] [extractor] === 完成: 抽取格式 ===
    """
    def decorator(func):
        def wrapper(*args, **kwargs):
            logger = logging.getLogger(func.__module__)
            logger.info("=== 开始: %s ===", operation)
            try:
                result = func(*args, **kwargs)
                logger.info("=== 完成: %s ===", operation)
                return result
            except Exception as e:
                logger.error("=== 失败: %s — %s ===", operation, e)
                raise
        return wrapper
    return decorator
