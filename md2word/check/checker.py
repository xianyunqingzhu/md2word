import json
from pathlib import Path

from docx import Document
from docx.opc.exceptions import PackageNotFoundError

from ..timing import record_size, step
from . import objects, pdf
from .document import Manuscript
from .lint import ENGLISH_CAPTION_FIX, SourceLocations, reference_fix, unused_label
from .report import Report


def _crossref_issues(report, errors, locations):
    known = {(issue.kind, issue.detail) for issue in report.content}
    for error in errors:
        label = error["label"]
        definitions = locations.labels.get(label, ())
        uses = locations.references.get(label, ())
        match error["kind"]:
            case "undefined_reference":
                kind, fix, positions = "未定义的引用", reference_fix(label), uses
            case "duplicate_label":
                new = unused_label(label, locations.labels) if definitions else f"{label}-2"
                kind, positions = "重复标签", definitions[1:]
                fix = f"把重复定义 `{{#{label}}}` 改为 `{{#{new}}}`，把指向该处的 `@{label}` 改为 `@{new}`。"
            case "unnumbered_reference":
                kind, positions = "引用了未编号的标题", uses
                fix = f"把 `@{label}` 换成对应标题文字。需要编号时，从该标题的属性块中删去 `.unnumbered`。"
            case "missing_english_caption":
                kind, fix, positions = "缺少英文题注", ENGLISH_CAPTION_FIX, definitions
            case other:
                kind, positions = other, definitions or uses
                fix = f"在 Markdown 中查找 `{label}`，核对对象的标签和引用是否一致后重新生成。"
        if (kind, label) not in known:
            report.add_content(next(iter(positions), None), kind, label, fix, context=f"第 {error['chapter']} 章")
            known.add((kind, label))


def inspect(docx: Path, profile: dict, *, crossref=None, pdf_path=None, pages_dir=None,
            updated=True, title=None, lint_issues=None, metadata=None, locations=None):
    with step("解析 DOCX 实际格式"):
        manifest = json.loads(crossref.read_text(encoding="utf-8")) if crossref else None
        report = Report(fallback_file=docx.name)
        try:
            document = Document(docx)
        except (OSError, ValueError, PackageNotFoundError) as error:
            raise ValueError(f"无法读取 DOCX {docx}。{error}") from error
        manuscript = Manuscript(document, profile, report, manifest, locations=locations)
    with step("汇总文稿写法问题"):
        report.content.extend(lint_issues or ())
        if manifest:
            _crossref_issues(report, manifest["errors"], manuscript.locations)
    with step("逐项比对段落和文字"):
        manuscript.paragraphs_and_runs()
    with step("结构检查"):
        manuscript.sections(updated, {**(metadata or {}), "title": title or document.core_properties.title})
        manuscript.matter(metadata)
        entries = manuscript.toc(updated)
    with step("逐项比对表格"):
        objects.tables(manuscript)
    with step("编号检查"):
        objects.numbering(manuscript, manifest)
    with step("内容与图片检查"):
        manuscript.content(source_checked=lint_issues is not None)
        objects.image_dpi(manuscript)
    if not updated and manuscript.has_toc:
        report.unverified.append("目录页码未经 Word 更新，未验证。")
    if pdf_path is not None:
        pdf.inspect(pdf_path, manuscript, entries, updated=updated, pages_dir=pages_dir)
    else:
        report.unverified.append("缺少配套 PDF，实际分页、印刷页码与表格跨页情况未验证。")
    record_size(lambda: {
        "段落数": len(manuscript.paragraphs),
        **{key: report.statistics.get(key) for key in ("图片数", "表格数", "公式数", "参考文献数", "PDF 页数")},
    })
    return report
