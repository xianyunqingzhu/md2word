import json
from pathlib import Path

from docx import Document
from docx.opc.exceptions import PackageNotFoundError

from . import objects, pdf
from .document import Manuscript
from .report import Problem, Report


def inspect(docx: Path, profile: dict, *, crossref=None, pdf_path=None, pages_dir=None,
            updated=True, title=None, lint_issues=None, metadata=None):
    manifest = json.loads(crossref.read_text(encoding="utf-8")) if crossref else None
    report = Report()
    try:
        document = Document(docx)
    except (OSError, ValueError, PackageNotFoundError) as error:
        raise ValueError(f"无法读取 DOCX {docx}。{error}") from error
    manuscript = Manuscript(document, profile, report, manifest)
    for issue in lint_issues or ():
        report.content.append(Problem(f"{issue.file}:{issue.line}", issue.kind, issue.detail, "按 Markdown 写作规范"))
    if manifest:
        kinds = {"undefined_reference": "未定义的引用", "duplicate_label": "重复标签",
                 "unnumbered_reference": "引用了未编号的标题", "missing_english_caption": "缺少英文题注"}
        for error in manifest["errors"]:
            kind = kinds.get(error["kind"], error["kind"])
            label = error["label"]
            if not any(p.item == kind and p.actual == label for p in report.content):
                report.content.append(Problem(f"第 {error['chapter']} 章", kind, label, "可核对的唯一标签"))
    manuscript.paragraphs_and_runs()
    manuscript.sections(updated, {**(metadata or {}), "title": title or document.core_properties.title})
    manuscript.matter(metadata)
    entries = manuscript.toc(updated)
    objects.tables(manuscript)
    objects.numbering(manuscript, manifest)
    manuscript.content(source_checked=lint_issues is not None)
    objects.image_dpi(manuscript)
    if not updated and manuscript.has_toc:
        report.unverified.append("目录页码未经 Word 更新，未验证。")
    if pdf_path is not None:
        pdf.inspect(pdf_path, manuscript, entries, updated=updated, pages_dir=pages_dir)
    else:
        report.unverified.append("缺少配套 PDF，实际分页、印刷页码与表格跨页情况未验证。")
    return report
