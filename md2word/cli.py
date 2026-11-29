from pathlib import Path
from typing import Annotated

import typer

from . import word_com
from .build import build as render_manuscript
from .check.checker import inspect as check_docx
from .check.lint import lint as check_manuscript
from .from_docx import convert as import_docx
from .manuscript import create_manuscript
from .reference import generate as generate_reference
from .sync_sizes import sync as sync_image_widths
from .templates import available_packages, read_mapping, template_path

app = typer.Typer(help="把规范 Markdown 生成 Word 文档。", add_completion=False)


@app.command()
def templates() -> None:
    """列出可生成 Word 的模板包及其说明。"""
    try:
        packages = list(available_packages())
    except OSError as error:
        typer.echo(str(error), err=True)
        raise typer.Exit(code=3) from error
    for name, description in packages:
        typer.echo(f"{name}  {description}")
    if not packages:
        typer.echo("没有可用的模板包。")


@app.command()
def new(
    manuscript_dir: Annotated[Path, typer.Argument(metavar="文稿目录")],
    template: Annotated[str, typer.Option("--template", metavar="模板包名")],
) -> None:
    """在新目录或空目录创建 Markdown 文稿骨架。"""
    try:
        folder = create_manuscript(manuscript_dir, template)
    except (OSError, ValueError) as error:
        typer.echo(str(error), err=True)
        raise typer.Exit(code=3) from error
    typer.echo(f"已创建文稿目录 {folder}。")


@app.command()
def build(manuscript_dir: Annotated[Path, typer.Argument(metavar="文稿目录")]) -> None:
    """从 Markdown 生成 Word、PDF、页面图片和检查报告。"""
    try:
        output, report = render_manuscript(manuscript_dir)
    except (OSError, ValueError) as error:
        typer.echo(str(error), err=True)
        raise typer.Exit(code=3) from error
    typer.echo(f"检查报告 {output / '检查报告.md'}")
    typer.echo(f"工具问题 {len(report.tools)} 项，内容问题 {len(report.content)} 项。")
    if report.exit_code:
        raise typer.Exit(code=report.exit_code)


@app.command()
def check(
    docx: Path,
    template: Annotated[Path, typer.Option("--template", metavar="模板包")],
    crossref: Annotated[Path | None, typer.Option("--crossref", metavar="编号记录")] = None,
) -> None:
    """按模板包检查 Word 格式。"""
    pdf = docx.with_suffix(".pdf")
    try:
        if not template.is_dir() and len(template.parts) == 1:
            template = template_path(template.name)
        report = check_docx(docx, read_mapping(template / "profile.yaml"), crossref=crossref,
                            pdf_path=pdf if pdf.is_file() else None)
    except (OSError, ValueError) as error:
        typer.echo(str(error), err=True)
        raise typer.Exit(code=3) from error
    typer.echo(report.markdown())
    if report.exit_code:
        raise typer.Exit(code=report.exit_code)


@app.command()
def from_docx(
    docx: Path,
    out: Annotated[Path, typer.Option("--out", metavar="文稿目录")],
) -> None:
    """把 Word 转回规范 Markdown。"""
    try:
        count = import_docx(docx, out)
    except (OSError, ValueError) as error:
        typer.echo(str(error), err=True)
        raise typer.Exit(code=3) from error
    typer.echo(f"已导出到 {out.resolve()}。待人工核对 {count} 项，详见 from-docx报告.md。")


@app.command()
def lint(manuscript_dir: Annotated[Path, typer.Argument(metavar="文稿目录")]) -> None:
    """检查 Markdown 文稿的内容写法。"""
    try:
        issues = check_manuscript(manuscript_dir)
    except (OSError, ValueError) as error:
        typer.echo(str(error), err=True)
        raise typer.Exit(code=3) from error
    for issue in issues:
        typer.echo(str(issue))
    typer.echo(f"内容问题 {len(issues)} 项。")
    if issues:
        raise typer.Exit(code=2)


@app.command()
def sync_sizes(
    docx: Path,
    manuscript_dir: Annotated[Path, typer.Argument(metavar="文稿目录")],
    dry_run: Annotated[bool, typer.Option("--dry-run", help="只列出变更，不写文件。")] = False,
) -> None:
    """把 Word 中的图片宽度写回 Markdown。"""
    try:
        changes, unmatched = sync_image_widths(docx, manuscript_dir, dry_run=dry_run)
    except (OSError, ValueError) as error:
        typer.echo(str(error), err=True)
        raise typer.Exit(code=3) from error
    if dry_run:
        typer.echo(f"预览 {len(changes)} 处图片宽度变更，未写入文件。")
    else:
        typer.echo(f"已写回 {len(changes)} 处图片宽度。")
    for change in changes:
        typer.echo(f"{change.label}  {change.old} → {change.new}  {change.file}:{change.line}")
    if unmatched:
        typer.echo("以下图片未写回。请在 Markdown 中补上图片或唯一的 fig: 标签，再重新生成 DOCX。")
        for issue in unmatched:
            typer.echo(issue)


@app.command()
def make_reference(template: Annotated[Path, typer.Argument(metavar="模板包")]) -> None:
    """按模板包的 profile.yaml 生成 reference.docx。"""
    try:
        output = generate_reference(template)
    except (OSError, ValueError) as error:
        typer.echo(str(error), err=True)
        raise typer.Exit(code=3) from error
    typer.echo(str(output))


@app.command()
def convert_doc(doc: Path) -> None:
    """用 Microsoft Word 在原文件旁生成同名 .docx。"""
    try:
        output = word_com.convert_doc(doc)
    except (OSError, ValueError) as error:
        typer.echo(str(error), err=True)
        raise typer.Exit(code=3) from error
    typer.echo(str(output))
