"""把规范 Markdown 转成待更新域的 Word 文档。"""

import json
import re
from pathlib import Path
from tempfile import TemporaryDirectory

from docx import Document
from docx.oxml.ns import qn
from docx.shared import Emu

from .check.checker import inspect
from .check.lint import lint
from .manuscript import manuscript_files
from .pandoc import run_pandoc
from .postprocess import captions, citations, cleanup, equations, headings, images, references, structure, tables
from .templates import load_package, read_mapping, template_path
from .word_com import export


_FILTER = Path(__file__).with_name("filters") / "crossref.lua"
_MARKDOWN = "markdown+tex_math_dollars+fenced_divs+pipe_tables"
_OUTPUTS = ("_stage1.docx", "crossref.json", "_stage2.docx")


def _source(folder):
    abstract = folder / "00-摘要.md"
    chapters = [path for path in manuscript_files(folder) if path != abstract]
    if not chapters:
        raise ValueError(f"{folder} 中没有按两位序号命名的正文章节。")
    # 摘要保留自己的 fenced div，后处理会把它们放入指定的分节。
    paths = [abstract, *chapters]
    return "\n\n".join(path.read_text(encoding="utf-8-sig").rstrip() for path in paths) + "\n"


def _require_pandoc():
    version = re.match(r"pandoc(?:\.exe)?\s+(\d+)(?:[.\s]|$)", run_pandoc("--version"), re.I)
    if not version or int(version[1]) < 3:
        raise ValueError("正向生成需要 Pandoc 3.0 或以上版本。")


def _metadata_options(profile):
    numbering = dict(profile["numbering"])
    numbering.update({f"heading_{i}": pattern for i, pattern in enumerate(numbering.pop("heading"), 1)})
    values = {f"numbering.{name}": value for name, value in numbering.items()}
    roles = profile["roles"]
    for key, role in (
        ("abstract", "abstract_body"), ("keywords", "keywords"), ("table_note", "table_note"),
        ("equation", "equation"), ("citation", "citation"),
    ):
        values[f"style.{key}"] = roles[role]["style"]
    values["acknowledgments"] = roles["acknowledgments_title"]["text"]
    return [f"--metadata=md2word.{key}={value}" for key, value in values.items()]


def _read_filter_data(path):
    def unpack(node):
        value = node["c"]
        if node["t"] == "MetaMap":
            return {key: unpack(item) for key, item in value.items()}
        if node["t"] == "MetaList":
            return [unpack(item) for item in value]
        return value

    return {key: unpack(node) for key, node in json.loads(path.read_text(encoding="utf-8"))["meta"].items()}


def _postprocess(document, metadata, profile, data):
    targets = data["targets"]
    roles = profile["roles"]
    bookmarks = {}
    for node in document._element.body.xpath(".//w:bookmarkStart"):
        # Pandoc 新版本会给内部书签名加前导下划线。
        name = node.get(qn("w:name")).removeprefix("_")
        if name.startswith("md2word_"):
            bookmarks[name] = node
    for target in targets:
        if target["marker"] not in bookmarks:
            raise ValueError(f"Pandoc 未写入 {target['label'] or target['number']} 的定位书签。")
    structure.apply(document, metadata, profile, bookmarks)
    headings.apply(document, roles, targets, bookmarks)
    page = document.sections[0]
    text_width = Emu(page.page_width - page.left_margin - page.right_margin)
    tables.apply(document, profile, text_width)
    captions.apply(document, profile, targets, bookmarks)
    equations.apply(document, roles, targets, bookmarks)
    citations.apply(document, profile)
    references.apply(document, profile)
    images.apply(document, profile["figure"], data["images"], text_width, targets, bookmarks)
    return cleanup.apply(document, targets, bookmarks, data["references"])


def _output_stem(title):
    name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", title).strip(" .") or "论文"
    if re.fullmatch(r"(?:CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(?:\..*)?", name, re.I):
        name = "_" + name
    return name


def build(folder: Path):
    folder = folder.resolve()
    if not folder.is_dir():
        raise FileNotFoundError(f"找不到文稿目录 {folder}。")
    metadata = read_mapping(folder / "meta.yaml")
    title = metadata.get("title")
    if not isinstance(title, str) or not title.strip():
        raise ValueError("meta.yaml 需要填写论文题目 title。")
    template = template_path(metadata.get("template"))
    profile = load_package(template)
    source = _source(folder)
    _require_pandoc()
    lint_issues = lint(folder, abstract_rules=profile["abstract"])

    output = folder / "build"
    output.mkdir(exist_ok=True)
    with TemporaryDirectory(prefix="md2word-", dir=output) as temporary:
        work = Path(temporary)
        bibliography = folder / "refs.bib"
        bibliography_args = ["--bibliography", bibliography] if bibliography.is_file() else []
        run_pandoc(
            "-f", _MARKDOWN, "--lua-filter", _FILTER, "--citeproc",
            "--csl", template / profile["bibliography"]["csl"], *bibliography_args,
            "--reference-doc", template / "reference.docx", "--resource-path", folder,
            *_metadata_options(profile), "-o", "_stage1.docx", cwd=work, source=source,
        )
        data = _read_filter_data(work / "filter-data.json")
        document = Document(work / "_stage1.docx")
        labels = _postprocess(document, metadata, profile, data)
        document.core_properties.title = title
        if isinstance(metadata.get("author"), str):
            document.core_properties.author = metadata["author"]
        document.save(work / "_stage2.docx")
        errors = [{**entry, "chapter": int(entry["chapter"])} for entry in data["errors"]]
        (work / "crossref.json").write_text(
            json.dumps({"labels": labels, "references": data["references"], "errors": errors},
                       ensure_ascii=False, indent=2) + "\n",
            encoding="utf-8",
        )
        stem = _output_stem(title)
        # 避免论文题目碰巧覆盖流水线的中间文件。
        if stem.casefold() in ("_stage1", "_stage2"):
            stem += "-论文"
        final = work / f"{stem}.docx"
        pdf = work / f"{stem}.pdf"
        updated = export(work / "_stage2.docx", final, pdf)
        report = inspect(final if updated else work / "_stage2.docx", profile,
                         crossref=work / "crossref.json", pdf_path=pdf, pages_dir=work / "pages",
                         updated=updated, title=title, lint_issues=lint_issues)
        (work / "检查报告.md").write_text(report.markdown(), encoding="utf-8")
        artifacts = (*_OUTPUTS, pdf.name, *((final.name,) if updated else ()), "检查报告.md")
        for filename in artifacts:
            (work / filename).replace(output / filename)
        pages = output / "pages"
        pages.mkdir(exist_ok=True)
        names = set()
        for page in (work / "pages").iterdir():
            page.replace(pages / page.name)
            names.add(page.name)
        for stale in pages.glob("page-*.png"):
            if stale.name not in names and re.fullmatch(r"page-\d{3,}\.png", stale.name):
                stale.unlink()
    return output, report
