import json
import re
from collections import Counter
from pathlib import Path
from zipfile import ZipFile

import pytest
import yaml
from docx import Document
from docx.oxml.ns import nsmap
from docx.shared import Pt
from lxml import etree
from PIL import Image
from typer.testing import CliRunner

from md2word.check.lint import lint
from md2word.cli import app
from md2word.manuscript import manuscript_files
from md2word.pandoc import run_pandoc
from md2word.revisions import accepted_docx
from md2word.timing import TIMING_FILE

FIXTURES = Path(__file__).parent / "fixtures"
DEMO = FIXTURES / "demo-thesis"
_W = f"{{{nsmap['w']}}}"
_NS = {"w": nsmap["w"], "m": nsmap["m"]}
_VISIBLE_REFS = {
    "fig:capacity-traces": "图1-1", "fig:test-split": "Figure 2", "fig:reference-window": "图2-1",
    "tbl:cell-groups": "表2.1", "tbl:cycle-window": "表2.2", "tbl:error-summary": "表3.1",
    "tbl:strata-errors": "表3.2", "sec:validation-window": "2.2节",
    "eq:retention": "式（2-1）", "eq:piecewise": "式（2-3）",
    "eq:mae": "式（3-1）", "eq:coverage": "式（3-2）",
}


def _fixture_text(path: Path) -> str:
    return "\n\n".join(file.read_text(encoding="utf-8") for file in manuscript_files(path))


def _pandoc_fixture(folder: Path) -> Path:
    text = _fixture_text(DEMO)
    headings = {
        "abstract": "# 摘要\n\n", "abstract-en": "# Abstract\n\n",
        "keywords": "关键词：", "keywords-en": "Keywords: ",
    }
    # 阶段 4 的编号与摘要样式尚未加入，临时文档用可见的 Word 标记模拟。
    text = re.sub(
        r"(?ms)^::: (abstract|abstract-en|keywords|keywords-en)\n(.+?)\n:::$",
        lambda found: headings[found[1]] + found[2], text,
    )
    text = text.replace("::: table-note", '::: {custom-style="Table Note"}')
    text = re.sub(r"\[@((?:fig|tbl|eq|sec):[a-z0-9-]+)\]", lambda found: _VISIBLE_REFS[found[1]], text)
    text = re.sub(r" \{#(?:fig|eq|sec|tbl):[a-z0-9-]+\}|\{#fig:[a-z0-9-]+\}", "", text)
    text = re.sub(r"\{#fig:[a-z0-9-]+ (?=width=)", "{", text)
    path = folder / "Pandoc 临时稿.docx"
    run_pandoc(
        "-f", "markdown", "-t", "docx", "--citeproc", "--csl", FIXTURES / "roundtrip.csl",
        "--bibliography", DEMO / "refs.bib", "--metadata-file", DEMO / "meta.yaml",
        "--metadata", "reference-section-title=参考文献", "--resource-path", DEMO,
        "-o", path, source=text,
    )
    return path


def _run(paragraph: etree._Element, text: str, *, style: str = "t", first: bool = False) -> etree._Element:
    run = etree.Element(_W + "r")
    content = etree.SubElement(run, _W + style)
    content.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    content.text = text
    if first:
        paragraph.insert(int(paragraph.find(_W + "pPr") is not None), run)
    else:
        paragraph.append(run)
    return run


def _edit_document(source: Path, destination: Path, edit) -> None:
    with ZipFile(source) as original, ZipFile(destination, "w") as changed:
        for member in original.infolist():
            content = original.read(member)
            if member.filename == "word/document.xml":
                root = etree.fromstring(content)
                edit(root)
                content = etree.tostring(root, encoding="UTF-8", xml_declaration=True)
            changed.writestr(member, content)


def _visible(paragraph: etree._Element) -> str:
    return "".join(paragraph.xpath(".//w:t/text()", namespaces=_NS))


def _style(paragraph: etree._Element) -> str:
    return next(iter(paragraph.xpath("w:pPr/w:pStyle/@w:val", namespaces=_NS)), "")


def _patch_demo(root: etree._Element) -> None:
    paragraphs = root.xpath("./w:body/w:p", namespaces=_NS)
    assert any(re.search(r"\[2[-–]4\]", _visible(paragraph)) for paragraph in paragraphs)
    figures = [p for p in paragraphs if _style(p) == "ImageCaption"]
    tables = [p for p in paragraphs if _style(p) == "TableCaption"]
    formulas = [p for p in paragraphs if p.find(f".//{{{nsmap['m']}}}oMathPara") is not None]
    assert (len(figures), len(tables), len(formulas)) == (4, 4, 6)
    for paragraph, prefix in zip(figures, ("图1-1 ", "Figure 2 ", "图2-1 ", "图3-1 "), strict=True):
        _run(paragraph, prefix, first=True)
    for paragraph, prefix in zip(tables, ("表2.1 ", "表2.2 ", "表3.1 ", "表3.2 "), strict=True):
        _run(paragraph, prefix, first=True)
    for paragraph, number in zip(formulas, ("2-1", "2-2", "2-3", "", "3-1", "3-2"), strict=True):
        if number:
            run = _run(paragraph, f"（{number}）")
            run.insert(0, etree.Element(_W + "tab"))

    chapter = secondary = tertiary = 0
    for paragraph in paragraphs:
        kind = _style(paragraph)
        if kind == "Heading1" and _visible(paragraph) in {"绪论", "分段模型与验证方案", "结果与讨论"}:
            chapter += 1
            secondary = tertiary = 0
            _run(paragraph, "第一章 " if chapter == 1 else f"{chapter} ", first=True)
        elif chapter and kind == "Heading2":
            secondary += 1
            tertiary = 0
            _run(paragraph, f"{chapter}.{secondary} ", first=True)
        elif chapter and kind == "Heading3":
            tertiary += 1
            _run(paragraph, f"{chapter}.{secondary}.{tertiary} ", first=True)

    edited = next(p for p in paragraphs if _visible(p).startswith("循环试验通常"))
    for number, tag, text in (
        (99, "del", "这句已经删除。"), (100, "ins", "这句来自已接受的修订。"),
    ):
        revision = etree.SubElement(edited, _W + tag, {_W + "id": str(number), _W + "author": "演示作者"})
        _run(revision, text, style="delText" if tag == "del" else "t")

    original_citation = next(run for p in paragraphs for run in p.iter(_W + "r") if _visible(run) == "[1]")
    properties = original_citation.find(_W + "rPr")
    if properties is None:
        properties = etree.Element(_W + "rPr")
        original_citation.insert(0, properties)
    etree.SubElement(properties, _W + "vertAlign", {_W + "val": "superscript"})
    original_citation.find(_W + "t").text = "1"


@pytest.fixture
def revised_demo(tmp_path):
    source = _pandoc_fixture(tmp_path)
    exported = tmp_path / "合成论文审阅版.docx"
    _edit_document(source, exported, _patch_demo)
    return exported


def _counts(folder: Path) -> dict:
    text = _fixture_text(folder)
    citations = re.findall(r"\[@[a-zA-Z][\w.-]*(?::[a-zA-Z][\w.-]*)?(?:; *@[a-zA-Z][\w.-]*)*\]", text)
    keys = re.findall(r"@([a-zA-Z][\w.:-]*)", " ".join(citations))
    return {
        "chapters": len([path for path in manuscript_files(folder) if path.name[:2] not in {"00", "99"}]),
        "figures": len(re.findall(r"(?m)^!\[", text)),
        "tables": len(re.findall(r"(?m)^: .+\{#tbl:", text)),
        "numbered_equations": len(re.findall(r"(?m)^\$\$ \{#eq:", text)),
        "equations": len(re.findall(r"(?m)^\$\$(?: \{#eq:[^}]+\})?$", text)) // 2,
        "citation_groups": len(citations),
        "citations": Counter(key.split(":")[0] if ":" in key else "bib" for key in keys),
        "bibliography": len(re.findall(r"(?m)^@[a-z]+\{", (folder / "refs.bib").read_text(encoding="utf-8"))),
    }


def test_lint_reports_only_the_five_fixture_errors():
    runner = CliRunner()
    good = runner.invoke(app, ["lint", str(DEMO)])
    assert good.exit_code == 0, good.output
    assert good.output.startswith("md2word: 通过 | 内容问题 0 | ")
    assert len(good.output.splitlines()) == 1
    bad = runner.invoke(app, ["lint", str(FIXTURES / "demo-thesis-bad")])
    assert bad.exit_code == 2, bad.output
    assert bad.output.startswith("md2word: 内容问题 | 内容问题 5 | ")
    assert len(bad.output.splitlines()) == 1
    issues = lint(FIXTURES / "demo-thesis-bad")
    assert Counter(issue.kind for issue in issues) == {
        "未定义的引用": 1, "bib 中不存在的 key": 1, "没有标签的图": 1,
        "关键词数量不符": 1, "手写的标题编号": 1,
    }
    detailed = runner.invoke(app, ["lint", str(FIXTURES / "demo-thesis-bad"), "--verbose"])
    assert detailed.exit_code == 2, detailed.output
    assert all(issue.markdown() in detailed.output for issue in issues)


def test_demo_image_resolution_and_long_table():
    for name, expected in (("capacity-traces.png", 300), ("prediction-errors.png", 72)):
        with Image.open(DEMO / "img" / name) as picture:
            assert round(picture.info["dpi"][0]) == expected
    chapter = (DEMO / "02-分段模型与验证方案.md").read_text(encoding="utf-8")
    rows = re.findall(r"(?m)^\| \d+ \| \d+\.\d+ \| 有效 \|$", chapter)
    assert len(rows) == 28


def test_docx_roundtrip_reconstructs_manuscript(revised_demo, tmp_path):
    output = tmp_path / "往返文稿"
    original = revised_demo.read_bytes()
    result = CliRunner().invoke(app, ["from-docx", str(revised_demo), "--out", str(output)])
    assert result.exit_code == 0, result.output
    assert result.output.startswith("md2word: 已转写 | 内容问题 0 | 文稿 ")
    assert len(result.output.splitlines()) == 1
    assert revised_demo.read_bytes() == original
    counts = _counts(output)
    assert counts == _counts(DEMO)
    timing = json.loads((output / TIMING_FILE).read_bytes())
    assert not timing["warnings"]
    assert {"接受修订", "Pandoc 转换 DOCX", "规范化 Markdown", "拆分章节", "导出图片", "写 from-docx 报告"} <= {
        row["name"] for row in timing["steps"]
    }
    assert timing["size"] == {
        "段落数": timing["size"]["段落数"], "图片数": counts["figures"], "表格数": counts["tables"],
        "公式数": counts["equations"], "参考文献数": counts["bibliography"], "PDF 页数": None,
    }
    assert timing["size"]["段落数"] > 0
    assert not lint(output)
    assert {path.name for path in manuscript_files(output)} == {path.name for path in manuscript_files(DEMO)}
    assert sorted(path.name for path in (output / "img").iterdir()) == [
        "fig-1-1.png", "fig-1-2.png", "fig-2-1.png", "fig-3-1.png",
    ]
    meta = yaml.safe_load((output / "meta.yaml").read_text(encoding="utf-8"))
    assert meta["title"] == "锂电池衰减的分段寿命估计"
    assert meta["template"] == "华理毕业论文"
    first = (output / "01-绪论.md").read_text(encoding="utf-8")
    assert "这句来自已接受的修订" in first
    assert "这句已经删除" not in first
    assert "# 第一章" not in first and "## 1.1" not in first
    assert "[@ref1]" in first
    assert "[@ref2; @ref3; @ref4]" in first
    assert "[@ref1; @ref3]" in first
    assert "如[@fig:auto-1-1]所示" in first
    assert "[@sec:auto-2-2]" in first
    method = (output / "02-分段模型与验证方案.md").read_text(encoding="utf-8")
    assert ": 按工况划分的虚拟电池数 {#tbl:auto-2-1}" in method
    assert "{#eq:auto-2-3}" in method
    assert "（2-3）" not in method
    assert "table-note" in method
    assert "待人工核对 0 项" in (output / "from-docx报告.md").read_text(encoding="utf-8")


def test_conversion_reports_unmatched_content_with_locations(tmp_path):
    document = Document()
    document.core_properties.title = "复核样稿"
    document.core_properties.author = "试读文档作者"
    document.add_heading("1 正文", level=1)
    text = document.add_paragraph("　　引用仍待核对，")
    text.add_run().add_break()
    text.add_run("请见图9-1和[17]。")
    document.add_comment(text.runs, "只出现在批注中的秘密文本", author="试读者")
    document.add_paragraph("图3-1 未对应的题注")
    document.add_heading("参考文献", level=1)
    document.add_paragraph("[1] 只有半条旧记录")
    source = tmp_path / "待核对.docx"
    document.save(source)
    output = tmp_path / "已恢复"

    result = CliRunner().invoke(app, ["from-docx", str(source), "--out", str(output)])
    assert result.exit_code == 0, result.output
    assert result.output.startswith("md2word: 已转写 | 内容问题 4 | 文稿 ")
    assert len(result.output.splitlines()) == 1
    report = (output / "from-docx报告.md").read_text(encoding="utf-8")
    assert "待人工核对 4 项" in report.splitlines()[0]
    assert len([line for line in report.splitlines() if line.startswith("- [ ] ")]) == 4
    assert report.index("## 统计") > report.index("## 内容问题")
    meta = yaml.safe_load((output / "meta.yaml").read_text(encoding="utf-8"))
    assert meta["title"] == "复核样稿" and meta["author"] == "试读文档作者"
    chapter = (output / "01-正文.md").read_text(encoding="utf-8")
    assert "只出现在批注中" not in chapter + report
    assert "　　" not in chapter
    assert any("引用仍待核对" in line and "图9-1" in line for line in chapter.splitlines())
    for number, line in enumerate(chapter.splitlines(), start=1):
        if "引用仍待核对" in line or "未对应的题注" in line:
            assert f"- [ ] 01-正文.md:{number} | " in report
    assert "- [ ] refs.bib:1 | " in report and "保留 key `ref1`" in report
    bib = (output / "refs.bib").read_text(encoding="utf-8")
    assert "% TODO 需人工核对" in bib
    assert "note = {只有半条旧记录}" in bib

    cleaned = tmp_path / "已接受.docx"
    accepted_docx(source, cleaned)
    with ZipFile(cleaned) as archive:
        assert "word/comments.xml" not in archive.namelist()
        assert b"commentRange" not in archive.read("word/document.xml")
        assert b"relationships/comments" not in archive.read("word/_rels/document.xml.rels")
    rerun = CliRunner().invoke(app, ["from-docx", str(source), "--out", str(output)])
    assert rerun.exit_code == 3
    assert (output / "01-正文.md").read_text(encoding="utf-8") == chapter


def test_revision_accepts_deleted_paragraph_break_and_table_row(tmp_path):
    document = Document()
    document.add_paragraph("合并前半")
    document.add_paragraph("和后半。")
    table = document.add_table(rows=2, cols=1)
    table.cell(0, 0).text = "保留"
    table.cell(1, 0).text = "整行删除"
    source = tmp_path / "原稿.docx"
    document.save(source)

    def edit(root):
        paragraph = root.find(f".//{_W}p")
        properties = etree.Element(_W + "pPr")
        paragraph.insert(0, properties)
        etree.SubElement(etree.SubElement(properties, _W + "rPr"), _W + "del")
        row = root.findall(f".//{_W}tr")[1]
        row_properties = etree.Element(_W + "trPr")
        row.insert(0, row_properties)
        etree.SubElement(row_properties, _W + "del")

    revised = tmp_path / "标记修订.docx"
    _edit_document(source, revised, edit)
    output = tmp_path / "接受修订.docx"
    accepted_docx(revised, output)
    cleaned = Document(output)
    assert [paragraph.text for paragraph in cleaned.paragraphs] == ["合并前半和后半。"]
    assert [row.cells[0].text for row in cleaned.tables[0].rows] == ["保留"]


def test_manual_contents_recovers_bookmarked_chapters(tmp_path):
    doc = Document()
    titles = ("第一项实验", "第二项实验")
    doc.add_paragraph("目 录")
    for index, title in enumerate(titles, 1):
        toc_entry = doc.add_paragraph()
        link = etree.SubElement(toc_entry._p, _W + "hyperlink", {_W + "anchor": f"chapter{index}"})
        _run(link, title)
        _run(toc_entry._p, f" {index + 2}")
    for index, title in enumerate(titles, 1):
        heading = doc.add_paragraph()
        etree.SubElement(heading._p, _W + "bookmarkStart", {
            _W + "id": str(index), _W + "name": f"chapter{index}",
        })
        etree.SubElement(heading._p, _W + "bookmarkEnd", {_W + "id": str(index)})
        heading.add_run(title)
        doc.add_paragraph(f"保留第 {index} 段实验正文。")
    source = tmp_path / "手工目录.docx"
    doc.save(source)

    folder = tmp_path / "文稿"
    result = CliRunner().invoke(app, ["from-docx", str(source), "--out", str(folder), "--verbose"])
    assert result.exit_code == 0, result.output
    assert "待人工核对" in result.output and "整条命令总耗时" in result.output
    for index, title in enumerate(titles, 1):
        chapter = (folder / f"{index:02d}-{title}.md").read_text(encoding="utf-8")
        assert chapter.startswith(f"# {title}")
        assert f"保留第 {index} 段实验正文。" in chapter
        assert "#chapter" not in chapter


def test_unstyled_formulas_use_the_number_in_their_own_chapter(tmp_path):
    source = tmp_path / "局部公式编号.docx"
    markdown = (
        "# 第一项\n\n式(1)给出第一个值。\n\n$x=1$ (1)\\\n**同段后续标题**\n\n"
        "# 第二项\n\n式(1)给出第二个值。\n\n$x=2$ (1)\n"
    )
    run_pandoc("-f", "markdown", "-o", source, source=markdown)
    doc = Document(source)
    last_symbol = doc._element.xpath(".//m:oMath//m:t")[-1]
    last_symbol.text += "  "
    last_symbol.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    doc.save(source)
    folder = tmp_path / "文稿"
    result = CliRunner().invoke(app, ["from-docx", str(source), "--out", str(folder)])
    assert result.exit_code == 0, result.output
    for index, heading in enumerate(("第一项", "第二项"), 1):
        chapter = (folder / f"{index:02d}-{heading}.md").read_text(encoding="utf-8")
        match = re.search(r"\$\$\s*x\s*=\s*" + str(index) + r"\s*\$\$ \{#(eq:[^}]+)\}", chapter)
        assert match, chapter
        assert f"[@{match[1]}]" in chapter
        if index == 1:
            assert "\n\n**同段后续标题**" in chapter
    assert "待人工核对 0 项" in (folder / "from-docx报告.md").read_text(encoding="utf-8")


def test_indented_formula_keeps_number_and_reference(tmp_path):
    source = tmp_path / "缩进公式.docx"
    reference = FIXTURES.parents[1] / "templates" / "华理毕业论文" / "reference.docx"
    run_pandoc(
        "-f", "markdown", "--reference-doc", reference, "-o", source,
        source="# 绪论\n\n> 保留这段引语。\n\n见式（1-1）。\n\n$x=2$ （1-1）\n",
    )
    document = Document(source)
    equation = next(paragraph for paragraph in document.paragraphs if paragraph._p.xpath("./m:oMath"))
    equation.style = "公式"
    equation.paragraph_format.left_indent = Pt(24)
    quote = next(paragraph for paragraph in document.paragraphs if paragraph.text == "保留这段引语。")
    quote.paragraph_format.left_indent = Pt(24)
    document.save(source)

    folder = tmp_path / "文稿"
    result = CliRunner().invoke(app, ["from-docx", str(source), "--out", str(folder)])

    assert result.exit_code == 0, result.output
    chapter = (folder / "01-绪论.md").read_text(encoding="utf-8")
    assert "见[@eq:auto-1-1]。" in chapter
    assert "$$ {#eq:auto-1-1}" in chapter
    assert "> 保留这段引语。" in chapter
    assert "待人工核对 0 项" in (folder / "from-docx报告.md").read_text(encoding="utf-8")


def test_numbered_sentence_before_image_and_lists_in_table_survive(tmp_path):
    doc = Document()
    doc.add_heading("实验记录", level=1)
    body = "图1 展示地图 1 的曲线。这句需要保留在正文。"
    doc.add_paragraph(body)
    doc.add_picture(str(DEMO / "img" / "test-split.png"))
    captions = doc.add_paragraph("图1 曲线题注")
    captions.add_run().add_break()
    captions.add_run("表1 评分档次")
    table = doc.add_table(rows=2, cols=1)
    table.cell(0, 0).text = "档次"
    cell = table.cell(1, 0)
    cell.paragraphs[0].text = "A 20"
    cell.paragraphs[0].style = "List Bullet"
    cell.add_paragraph("B 17", style="List Bullet")
    source = tmp_path / "文字引用和评分表.docx"
    doc.save(source)

    folder = tmp_path / "文稿"
    result = CliRunner().invoke(app, ["from-docx", str(source), "--out", str(folder)])
    assert result.exit_code == 0, result.output
    chapter = (folder / "01-实验记录.md").read_text(encoding="utf-8")
    assert "[@fig:auto-1] 展示地图 1 的曲线。这句需要保留在正文。" in chapter
    assert re.search(r"!\[曲线题注\].*\n\n: 评分档次", chapter)
    assert "A 20 B 17" in chapter


def test_reverse_conversion_preserves_the_visible_crop(tmp_path):
    asset = tmp_path / "左右两色.png"
    image = Image.new("RGB", (40, 20), "red")
    image.paste("blue", (20, 0, 40, 20))
    image.save(asset)
    doc = Document()
    doc.add_heading("裁剪", level=1)
    for index, edge in enumerate(("l", "r"), 1):
        drawing = doc.add_picture(str(asset))._inline
        fill = drawing.xpath(".//pic:blipFill")[0]
        rect = etree.Element(f"{{{nsmap['a']}}}srcRect", {edge: "50000"})
        fill.insert(1, rect)
        doc.add_paragraph(f"图{index} 裁剪示例")
    source = tmp_path / "图片裁剪.docx"
    doc.save(source)
    folder = tmp_path / "文稿"
    result = CliRunner().invoke(app, ["from-docx", str(source), "--out", str(folder)])
    assert result.exit_code == 0, result.output
    for index, expected in enumerate(((0, 0, 255, 255), (255, 0, 0, 255)), 1):
        with Image.open(folder / "img" / f"fig-1-{index}.png") as picture:
            assert picture.size == (20, 20)
            assert picture.getpixel((5, 5)) == expected
