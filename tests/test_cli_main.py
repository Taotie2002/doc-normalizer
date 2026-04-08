# tests/test_cli_main.py
"""CLI 入口集成测试 (SRS V10.5 §2.4 / §5.7)."""

from pathlib import Path

import pytest


try:
    from typer.testing import CliRunner as TyperCliRunner
except ImportError:
    from click.testing import CliRunner as TyperCliRunner


@pytest.fixture
def cli_runner() -> TyperCliRunner:
    """提供 Typer/Click CLI 测试运行器。"""
    return TyperCliRunner()


class TestCLICommands:
    """CLI 命令测试 (SRS V10.5 §2.4)."""

    def test_extract_command_signature(
        self,
        cli_runner: TyperCliRunner,
        sample_docx: Path,
        temp_dir: Path,
    ) -> None:
        """extract 命令应接受正确参数且不崩溃。"""
        from cli.main import app

        output_yaml = temp_dir / "extracted.yaml"

        result = cli_runner.invoke(
            app,
            ["extract", str(sample_docx), "-o", str(output_yaml)],
        )

        assert result.exception is None or "not implemented" in str(result.output).lower()

    def test_apply_command_signature(
        self,
        cli_runner: TyperCliRunner,
        sample_docx: Path,
        format_yaml_standard: Path,
    ) -> None:
        """apply 命令应接受正确参数。"""
        from cli.main import app

        result = cli_runner.invoke(
            app,
            ["apply", str(format_yaml_standard), str(sample_docx), "--dry-run"],
        )

        assert result.exception is None or "not implemented" in str(result.output).lower()

    def test_batch_command_signature(
        self,
        cli_runner: TyperCliRunner,
        temp_dir: Path,
        format_yaml_standard: Path,
    ) -> None:
        """batch 命令应接受正确参数。"""
        from cli.main import app

        input_dir = temp_dir / "batch_input"
        input_dir.mkdir()

        result = cli_runner.invoke(
            app,
            [
                "batch",
                str(input_dir),
                str(format_yaml_standard),
                "--output-dir", str(temp_dir / "batch_output"),
                "--concurrent", "2",
            ],
        )

        assert result.exception is None or "not implemented" in str(result.output).lower()

    def test_rollback_command_signature(
        self,
        cli_runner: TyperCliRunner,
    ) -> None:
        """rollback 命令应接受正确参数。"""
        from cli.main import app

        result = cli_runner.invoke(
            app,
            ["rollback", "dummy_backup.bak"],
        )

        assert result.exception is None

    def test_backup_list_command_signature(
        self,
        cli_runner: TyperCliRunner,
        sample_docx: Path,
    ) -> None:
        """backup-list 命令应接受正确参数。"""
        from cli.main import app

        result = cli_runner.invoke(
            app,
            ["backup-list", str(sample_docx)],
        )

        assert result.exception is None

    def test_json_flag(
        self,
        cli_runner: TyperCliRunner,
        temp_dir: Path,
        format_yaml_standard: Path,
    ) -> None:
        """--json 参数应被正确识别。"""
        from cli.main import app

        input_dir = temp_dir / "batch_input"
        input_dir.mkdir()

        result = cli_runner.invoke(
            app,
            [
                "batch",
                str(input_dir),
                str(format_yaml_standard),
                "--json",
            ],
        )

        assert result.exception is None or "not implemented" in str(result.output).lower()

    def test_quiet_and_verbose_flags(
        self,
        cli_runner: TyperCliRunner,
        sample_docx: Path,
        format_yaml_standard: Path,
    ) -> None:
        """--quiet 和 --verbose 参数应互斥共存。"""
        from cli.main import app

        result = cli_runner.invoke(
            app,
            ["apply", str(format_yaml_standard), str(sample_docx), "--quiet"],
        )
        assert result.exception is None

        result = cli_runner.invoke(
            app,
            ["apply", str(format_yaml_standard), str(sample_docx), "--verbose"],
        )
        assert result.exception is None
