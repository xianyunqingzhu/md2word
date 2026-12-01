"""把规范 Markdown 转成待更新域的 Word 文档。"""

import json
import re
from pathlib import Path
from shutil import copyfile
from tempfile import TemporaryDirectory

from docx import Document
from docx.oxml.ns import qn
from docx.shared import Emu

from .check.checker import inspect
from .check.lint import SourceLocations, lint
from .manuscript import bibliography_keys, manuscript_files, subdocuments
from .pandoc import plain_text, run_pandoc
from .postprocess import captions, citations, cleanup, equations, headings, images, references, structure, tables
from .templates import DIVISIONS, division_role, load_package, matter_blocks, read_mapping, template_path
from .timing import step
from .word_com import export


_FILTER = Path(__file__).with_name("filters") / "crossref.lua"
_BIB_LANGUAGE = _FILTER.with_name("bibliography-language.lua")
_MARKDOWN = "markdown+tex_math_dollars+fenced_divs+pipe_tables"
_OUTPUTS = ("_stage1.docx", "crossref.json", "_stage2.docx")


def _source(folder, parts=None):
    if parts is not None:
        if not parts:
            raise ValueError(f"{folder} 中没有按两位序号命名的译文。")
        return "\n\n".join(f":::: {{#md2word_part_{index}}}\n\n{part.content.rstrip()}\n\n::::"
                           for index, part in enumerate(parts, 1)) + "\n"
    abstract = folder / "00-摘要.md"
    chapters = [path for path in manuscript_files(folder) if path != abstract]
    if not chapters:
        raise ValueError(f"{folder} 中没有按两位序号命名的正文章节。")
    # 摘要保留自己的 fenced div，后处理会把它们放入指定的分节。
    paths = [abstract, *chapters] if abstract.is_file() else chapters
    return "\n\n".join(path.read_text(encoding="utf-8-sig").rstrip() for path in paths) + "\n"


def _require_pandoc():
    version = re.match(r"pandoc(?:\.exe)?\s+(\d+)(?:[.\s]|$)", run_pandoc("--version"), re.I)
    if not version or int(version[1]) < 3:
        raise ValueError("正向生成需要 Pandoc 3.0 或以上版本。")


def _metadata_options(profile):
    numbering = dict(profile["numbering"])
    if numbering.get("scope") == "chapter":
        numbering.pop("scope")
    numbering.update({f"heading_{i}": pattern for i, pattern in enumerate(numbering.pop("heading"), 1)})
    values = {f"numbering.{name}": value for name, value in numbering.items()}
    roles = profile["roles"]
    for key, role in (
        ("abstract", division_role(profile, "abstract_zh")), ("keywords", division_role(profile, "keywords_zh")),
        ("table_note", "table_note"),
        ("equation", "equation"), ("citation", "citation"),
    ):
        values[f"style.{key}"] = roles[role]["style"]
    values["acknowledgments"] = roles["acknowledgments_title"]["text"]
    blocks = [block["id"] for block in matter_blocks(profile)]
    order = []
    for block in blocks:
        order.append(DIVISIONS.get(block, block))
        if block in ("abstract_zh", "abstract_en") and (keywords := block.replace("abstract", "keywords", 1)) not in blocks:
            order.append(DIVISIONS[keywords])
    values["matter_order"] = ",".join(order)
    for name in ("abstract_en", "keywords_en"):
        if (role := division_role(profile, name)) not in ("abstract_body", "keywords"):
            values[f"style.{name}"] = roles[role]["style"]
    if profile.get("caption", {}).get("bilingual"):
        for kind in ("figure", "table"):
            values[f"caption.{kind}_en"] = profile["caption"][f"{kind}_en"]
    if profile["bibliography"].get("numbered"):
        values["bibliography_title"] = roles["bibliography_title"]["text"]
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


def _postprocess(document, metadata, profile, data, parts, sources):
    targets = data["targets"]
    roles = profile["roles"]
    with step("定位书签"):
        bookmarks = {}
        for node in document._element.body.xpath(".//w:bookmarkStart"):
            # Pandoc 新版本会给内部书签名加前导下划线。
            name = node.get(qn("w:name")).removeprefix("_")
            if name.startswith("md2word_"):
                bookmarks[name] = node
        for target in targets:
            if target["marker"] not in bookmarks:
                raise ValueError(f"Pandoc 未写入 {target['label'] or target['number']} 的定位书签。")
    with step("structure"):
        structure.apply(document, metadata, profile, bookmarks, targets, parts or (), sources)
    with step("headings"):
        headings.apply(document, roles, targets, bookmarks)
    with step("tables"):
        page = document.sections[0]
        text_width = Emu(page.page_width - page.left_margin - page.right_margin)
        tables.apply(document, profile, text_width)
    with step("captions"):
        captions.apply(document, profile, targets, bookmarks)
    with step("equations"):
        equations.apply(document, roles, targets, bookmarks)
    with step("citations"):
        citations.apply(document, profile)
    with step("references"):
        references.apply(document, profile)
    with step("images"):
        images.apply(document, profile["figure"], data["images"], text_width, targets, bookmarks)
    with step("cleanup"):
        return cleanup.apply(document, targets, bookmarks, data["references"])


def _bibliography_options(folder, profile, work):
    bibliography = folder / "refs.bib"
    if not bibliography.is_file():
        return [], []
    settings = profile["bibliography"]
    if not settings.get("et_al_english"):
        return ["--bibliography", bibliography], []
    # BibTeX 的 language 字段不会传给 citeproc，Pandoc 使用 langid。
    source = bibliography.read_text(encoding="utf-8-sig")
    normalized = re.sub(r"(?im)(^[ \t]*|,[ \t]*)language(?=\s*=)", r"\1langid", source)
    bibliography = work / "refs.bib"
    bibliography.write_text(normalized, encoding="utf-8", newline="\n")
    options = [f"--metadata=md2word.bibliography.{key}={settings[key]}" for key in ("et_al_base", "et_al_english")]
    return ["--bibliography", bibliography], [*options, "--lua-filter", _BIB_LANGUAGE]


def _translation_sources(parts, folder, csl, work, bibliography_args, language_args):
    available = bibliography_keys(folder)
    keys = list(dict.fromkeys(key for part in parts if (key := part.value("source")) in available))
    if not keys:
        return {}
    # 只为出处生成著录，保留正文引文自身的首次引用顺序。
    citations = "; ".join("@" + key for key in keys)
    with step("Pandoc 转换译文出处"):
        result = run_pandoc("--citeproc", *bibliography_args, "--csl", csl.name, *language_args,
                            "--to=json", source=f"---\nnocite: '[{citations}]'\n---\n", cwd=work)
    formatted = {}
    for block in json.loads(result)["blocks"]:
        if block["t"] == "Div" and block["c"][0][0] == "refs":
            for entry in block["c"][1]:
                if entry["t"] == "Div" and entry["c"][0][0].startswith("ref-"):
                    key = entry["c"][0][0].removeprefix("ref-")
                    formatted[key] = re.sub(r"^\s*\[\d+]\s*", "", plain_text(entry["c"][1]))
    return formatted


def _output_stem(title):
    name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", title).strip(" .") or "论文"
    if re.fullmatch(r"(?:CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(?:\..*)?", name, re.I):
        name = "_" + name
    return name


def build(folder: Path):
    folder = folder.resolve()
    if not folder.is_dir():
        raise FileNotFoundError(f"找不到文稿目录 {folder}。")
    with step("读取 meta"):
        metadata = read_mapping(folder / "meta.yaml")
    with step("读取 profile"):
        template = template_path(metadata.get("template"))
        profile = load_package(template)
    with step("合并 Markdown"):
        metadata = {**profile.get("metadata_defaults", {}), **metadata}
        parts = subdocuments(folder) if profile.get("subdocuments") else None
        title = metadata.get("title") or (parts[0].title if parts else None)
        if not isinstance(title, str) or not title.strip():
            raise ValueError("meta.yaml 需要填写论文题目 title。")
        metadata["title"] = title
        title = " ".join(title.splitlines())
        source = _source(folder, parts)
    with step("检查 Pandoc 版本"):
        _require_pandoc()
    with step("lint"):
        locations = SourceLocations()
        lint_issues = lint(folder, profile=profile, parts=parts, locations=locations)

    output = folder / "build"
    output.mkdir(exist_ok=True)
    with TemporaryDirectory(prefix="md2word-", dir=output) as temporary:
        work = Path(temporary)
        with step("准备 Pandoc 输入"):
            csl = template / profile["bibliography"]["csl"]
            # Pandoc 会把 --csl 的值存入 DOCX 自定义属性，用相对文件名使生成结果可移植。
            copyfile(csl, work / csl.name)
            bibliography_args, language_args = _bibliography_options(folder, profile, work)
            options = _metadata_options(profile)
        with step("Pandoc 调用"):
            run_pandoc(
                "-f", _MARKDOWN, "--lua-filter", _FILTER, "--citeproc",
                "--csl", csl.name, *bibliography_args, *language_args,
                "--reference-doc", template / "reference.docx", "--resource-path", folder,
                *options, "-o", "_stage1.docx", cwd=work, source=source,
            )
        with step("读取 Pandoc 输出"):
            data = _read_filter_data(work / "filter-data.json")
            document = Document(work / "_stage1.docx")
        sources = _translation_sources(parts, folder, csl, work, bibliography_args, language_args) if parts else {}
        with step("后处理"):
            labels = _postprocess(document, metadata, profile, data, parts, sources)
        with step("保存 _stage2.docx"):
            document.core_properties.title = title
            if isinstance(metadata.get("author"), str):
                document.core_properties.author = metadata["author"]
            document.save(work / "_stage2.docx")
        with step("写 crossref.json"):
            errors = [{**entry, "chapter": int(entry["chapter"])} for entry in data["errors"]]
            manifest = {"labels": labels, "references": data["references"], "errors": errors}
            if parts:
                manifest["subdocuments"] = [
                    {"title": part.title, "author-info": part.value("author-info"), "source": sources.get(part.value("source"), "")}
                    for part in parts
                ]
            (work / "crossref.json").write_text(
                json.dumps(manifest, ensure_ascii=False, indent=2) + "\n",
                encoding="utf-8", newline="\n",
            )
        stem = _output_stem(title)
        # 避免论文题目碰巧覆盖流水线的中间文件。
        if stem.casefold() in ("_stage1", "_stage2"):
            stem += "-论文"
        final = work / f"{stem}.docx"
        pdf = work / f"{stem}.pdf"
        with step("Word 后台"):
            updated = export(work / "_stage2.docx", final, pdf)
        with step("检查"):
            report = inspect(final if updated else work / "_stage2.docx", profile,
                             crossref=work / "crossref.json", pdf_path=pdf, pages_dir=work / "pages",
                             updated=updated, title=title, lint_issues=lint_issues, metadata=metadata, locations=locations)
            report.document_name = final.name if updated else pdf.name
            with step("写检查报告"):
                (work / "检查报告.md").write_text(report.markdown(), encoding="utf-8", newline="\n")
        with step("放置成稿和页面截图"):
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
