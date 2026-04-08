# cli/main.py
"""CLI entry point for doc-normalizer."""

from pathlib import Path
from typing import Optional

import typer
from rich.console import Console

app = typer.Typer(
    name="doc-normalizer",
    help="Doc/Docx 文档格式标准化工具",
)
console = Console()


@app.command()
def extract(
    input: Path = typer.Argument(..., help="标准文档路径 (.docx)"),
    output: Path = typer.Option(..., "-o", "--output", help="输出格式描述文件路径 (.yaml)"),
    mode: str = typer.Option("standard", "-m", "--mode", help="抽取模式: minimal | standard | full"),
    json: bool = typer.Option(False, "--json", help="JSON格式输出"),
    quiet: bool = typer.Option(False, "--quiet", help="仅输出错误"),
    verbose: bool = typer.Option(False, "--verbose", help="详细输出（含调试信息）"),
) -> None:
    """从标准文档抽取格式特征，生成格式描述文件."""
    pass


@app.command()
def apply(
    format: Path = typer.Argument(..., help="格式描述文件路径 (.yaml)"),
    target: Path = typer.Argument(..., help="目标文档路径 (.docx)"),
    dry_run: bool = typer.Option(False, "--dry-run", help="仅生成差异报告，不修改文件"),
    json: bool = typer.Option(False, "--json", help="JSON格式输出"),
    quiet: bool = typer.Option(False, "--quiet", help="仅输出错误"),
    verbose: bool = typer.Option(False, "--verbose", help="详细输出（含调试信息）"),
) -> None:
    """将格式描述文件的格式强制应用到目标文档."""
    pass


@app.command()
def diff(
    format: Path = typer.Argument(..., help="格式描述文件路径 (.yaml)"),
    target: Path = typer.Argument(..., help="目标文档路径 (.docx)"),
    json: bool = typer.Option(False, "--json", help="JSON格式输出"),
    quiet: bool = typer.Option(False, "--quiet", help="仅输出错误"),
    verbose: bool = typer.Option(False, "--verbose", help="详细输出（含调试信息）"),
) -> None:
    """对比格式描述文件与目标文档的格式差异."""
    pass


@app.command()
def batch(
    input_dir: Path = typer.Argument(..., help="待处理文档目录路径"),
    format_yaml: Path = typer.Argument(..., help="格式描述文件路径 (.yaml)"),
    output_dir: Optional[Path] = typer.Option(None, "--output-dir", help="输出目录路径"),
    concurrent: Optional[int] = typer.Option(None, "--concurrent", help="最大并发数"),
    json: bool = typer.Option(False, "--json", help="JSON格式输出"),
    quiet: bool = typer.Option(False, "--quiet", help="仅输出错误"),
) -> None:
    """批量处理目录下所有 .docx 文件."""
    pass


@app.command()
def rollback(
    backup_file: Path = typer.Argument(..., help="备份文件路径"),
    to_version: Optional[int] = typer.Option(None, "--to-version", help="回滚到指定版本号"),
) -> None:
    """回滚到指定备份版本."""
    pass


@app.command()
def backup_list(
    target: Path = typer.Argument(..., help="目标文档路径 (.docx)"),
    json: bool = typer.Option(False, "--json", help="JSON格式输出"),
) -> None:
    """列出目标文档的所有可用备份版本."""
    pass


if __name__ == "__main__":
    app()
