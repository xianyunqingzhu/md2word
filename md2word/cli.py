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
from .timing import TIMING_FILE, collect, step

app = typer.Typer(help="把规范 Markdown 生成 Word 文档。", add_completion=False)
Verbose = Annotated[bool, typer.Option("--verbose", help="显示详细输出。")]


def _summary(status, timing, *parts):
    seconds = timing.total_seconds
    elapsed = f"{seconds:.1f}s" if seconds is not None else "用时未知"
    typer.echo(" | ".join((f"md2word: {status}", *parts, elapsed)))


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
def build(manuscript_dir: Annotated[Path, typer.Argument(metavar="文稿目录")], verbose: Verbose = False) -> None:
    """从 Markdown 生成 Word、PDF、页面图片和检查报告。"""
    try:
        with collect("build") as timing:
            output, report = render_manuscript(manuscript_dir)
    except (OSError, ValueError) as error:
        typer.echo(str(error), err=True)
        if verbose:
            timing.show()
        raise typer.Exit(code=3) from error
    timing.write(output / TIMING_FILE)
    if verbose:
        typer.echo(f"检查报告 {output / '检查报告.md'}")
        typer.echo(f"工具问题 {len(report.tools)} 项，内容问题 {len(report.content)} 项。")
        timing.show()
    else:
        build_dir = manuscript_dir / output.name
        status = ("通过", "工具问题", "内容问题")[report.exit_code]
        _summary(status, timing, f"工具问题 {len(report.tools)}", f"内容问题 {len(report.content)}",
                 f"成稿 {(build_dir / report.document_name).as_posix()}", f"报告 {(build_dir / '检查报告.md').as_posix()}")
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
    with collect("check") as timing:
        try:
            with step("读取 profile"):
                if not template.is_dir() and len(template.parts) == 1:
                    template = template_path(template.name)
                profile = read_mapping(template / "profile.yaml")
            report = check_docx(docx, profile, crossref=crossref, pdf_path=pdf if pdf.is_file() else None)
        except (OSError, ValueError) as error:
            typer.echo(str(error), err=True)
            raise typer.Exit(code=3) from error
        with step("输出检查报告"):
            typer.echo(report.markdown())
    timing.show()
    if report.exit_code:
        raise typer.Exit(code=report.exit_code)


@app.command()
def from_docx(
    docx: Path,
    out: Annotated[Path, typer.Option("--out", metavar="文稿目录")],
    verbose: Verbose = False,
) -> None:
    """把 Word 转回规范 Markdown。"""
    try:
        with collect("from-docx") as timing:
            count = import_docx(docx, out)
    except (OSError, ValueError) as error:
        typer.echo(str(error), err=True)
        if verbose:
            timing.show()
        raise typer.Exit(code=3) from error
    timing.write(out / TIMING_FILE)
    if verbose:
        typer.echo(f"已导出到 {out.resolve()}。待人工核对 {count} 项，详见 from-docx报告.md。")
        timing.show()
    else:
        _summary("已转写", timing, f"内容问题 {count}", f"文稿 {out.as_posix()}",
                 f"报告 {(out / 'from-docx报告.md').as_posix()}")


@app.command()
def lint(manuscript_dir: Annotated[Path, typer.Argument(metavar="文稿目录")], verbose: Verbose = False) -> None:
    """检查 Markdown 文稿的内容写法。"""
    try:
        with collect("lint") as timing:
            issues = check_manuscript(manuscript_dir)
    except (OSError, ValueError) as error:
        typer.echo(str(error), err=True)
        raise typer.Exit(code=3) from error
    if verbose:
        for issue in issues:
            typer.echo(issue.markdown())
        typer.echo(f"内容问题 {len(issues)} 项。")
    else:
        _summary("内容问题" if issues else "通过", timing, f"内容问题 {len(issues)}")
    if issues:
        raise typer.Exit(code=2)


@app.command()
def sync_sizes(
    docx: Path,
    manuscript_dir: Annotated[Path, typer.Argument(metavar="文稿目录")],
    dry_run: Annotated[bool, typer.Option("--dry-run", help="只列出变更，不写文件。")] = False,
    verbose: Verbose = False,
) -> None:
    """把 Word 中的图片宽度写回 Markdown。"""
    try:
        with collect("sync-sizes") as timing:
            changes, unmatched = sync_image_widths(docx, manuscript_dir, dry_run=dry_run)
    except (OSError, ValueError) as error:
        typer.echo(str(error), err=True)
        raise typer.Exit(code=3) from error
    if not verbose:
        _summary("预览" if dry_run else "已写回", timing, f"图片宽度变更 {len(changes)}", f"未匹配 {len(unmatched)}")
        return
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
