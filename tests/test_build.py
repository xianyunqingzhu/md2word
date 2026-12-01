import json
import re
import subprocess
from hashlib import sha256
from pathlib import Path
from shutil import copytree, ignore_patterns
from zipfile import ZipFile

import pytest
import yaml
from docx import Document
from docx.oxml.ns import qn
from docx.shared import Twips
from lxml import etree
from PIL import Image
from typer.testing import CliRunner

from md2word.cli import app
from md2word.fields import fields
from md2word.from_docx import convert
from md2word.ooxml import add, element
from md2word.timing import TIMING_FILE


FIXTURES = Path(__file__).parent / "fixtures"
PROFILE_PATH = FIXTURES.parents[1] / "templates" / "华理毕业论文" / "profile.yaml"
OUTPUTS = {"_stage1.docx", "_stage2.docx", "crossref.json", "检查报告.md", "pages"}


def _copy_fixture(name, destination):
    return copytree(FIXTURES / name, destination, ignore=ignore_patterns("build"))


def _read_build(folder):
    output = folder / "build"
    assert OUTPUTS <= {path.name for path in output.iterdir()}
    data = json.loads((output / "crossref.json").read_text(encoding="utf-8"))
    return Document(output / "_stage2.docx"), data


@pytest.fixture(scope="module")
def demo(tmp_path_factory):
    folder = _copy_fixture("demo-thesis", tmp_path_factory.mktemp("build") / "待排版 文稿")
    result = CliRunner().invoke(app, ["build", str(folder)])
    assert result.exit_code == 0, result.output
    assert result.output.startswith("md2word: 通过 | 工具问题 0 | 内容问题 0 | 成稿 ")
    assert len(result.output.splitlines()) == 1
    artifact = result.output.split(" | 成稿 ", 1)[1].split(" | 报告 ", 1)[0]
    assert Path(artifact).is_file() and Path(artifact).name != "_stage2.docx"
    document, data = _read_build(folder)
    profile = yaml.safe_load(PROFILE_PATH.read_text(encoding="utf-8"))
    return document, data, folder, profile


def _by_style(document, role):
    return [p for p in document.paragraphs if p.style.name == role["style"]]


def test_thesis_matches_baseline(demo):
    _, _, folder, _ = demo
    baseline = Path(__file__).with_name("baseline") / "毕业论文"
    output = folder / "build"
    assert (output / "crossref.json").read_bytes() == (baseline / "crossref.json").read_bytes()
    expected = dict(line.split("  ", 1)[::-1] for line in
                    (baseline / "stage2.sha256").read_text(encoding="utf-8").splitlines())
    with ZipFile(output / "_stage2.docx") as archive:
        assert set(archive.namelist()) == set(expected)
        for name, fingerprint in expected.items():
            data = archive.read(name)
            if name == "docProps/core.xml":
                root = etree.fromstring(data)
                for node in root:
                    if etree.QName(node).localname in {"created", "modified", "lastPrinted"}:
                        node.text = None
                data = etree.tostring(root)
            assert sha256(data).hexdigest() == fingerprint, name


def test_build_records_step_timings_and_size(demo):
    _, _, folder, _ = demo
    output = folder / "build"
    timing = json.loads((output / TIMING_FILE).read_bytes())
    steps = {row["name"]: row for row in timing["steps"]}
    assert timing["total_seconds"] > 0
    assert not timing["warnings"]
    assert steps["Pandoc 调用"]["depth"] == 0
    for name in ("structure", "headings", "tables", "captions", "equations", "citations", "references", "images", "cleanup",
                 "解析 DOCX 实际格式", "逐项比对段落和文字", "结构检查", "编号检查", "PDF 检查", "写检查报告"):
        assert steps[name]["depth"] == 1 and steps[name]["seconds"] >= 0
    size = timing["size"]
    assert all(value > 0 for value in size.values())
    assert size["PDF 页数"] == len(list((output / "pages").glob("page-*.png")))
    assert steps["PDF 渲染为 PNG"]["detail"] == f"{size['PDF 页数']} 页"
    if "LibreOffice 回退导出 PDF" not in steps:
        for name in ("启动 Word 进程", "打开 Word 文档", "Fields.Update 第 1 轮", "Fields.Update 第 2 轮",
                     "TablesOfContents.Update", "Word 保存 DOCX", "Word 导出 PDF", "关闭 Word 文档", "退出 Word"):
            assert steps[name]["depth"] == 2 and steps[name]["seconds"] >= 0


def test_build_sections_and_fields(demo):
    document, _, folder, profile = demo
    roles = profile["roles"]
    meta = yaml.safe_load((folder / "meta.yaml").read_text(encoding="utf-8"))
    rules = [rule for rule in profile["sections"] if rule["new_section"]]
    assert len(document.sections) == len(rules) == 4
    for section, rule in zip(document.sections, rules, strict=True):
        attributes = section._sectPr.xpath("w:pgNumType")[0]
        assert attributes.get(qn("w:fmt")) == rule["page_format"]
        expected_start = str(rule["page_start"]) if rule["page_start"] is not None else None
        assert attributes.get(qn("w:start")) == expected_start
        assert not section.different_first_page_header_footer
        assert not section.header.is_linked_to_previous
        assert not section.footer.is_linked_to_previous
        assert section.header.paragraphs[0].text.rstrip("\t") == meta["title"]
        header_fields = section.header._element.xpath(".//w:instrText/text()")
        footer_fields = section.footer._element.xpath(".//w:instrText/text()")
        assert header_fields == ([" PAGE "] if rule["page_location"] == "header_right" else [])
        assert footer_fields == ([" PAGE "] if rule["page_location"] == "footer_center" else [])
    toc = document._element.body.xpath("./w:p[w:r/w:instrText]")[0]
    assert toc.xpath(".//w:instrText/text()") == [' TOC \\o "1-3" \\h \\z \\u ']
    assert toc.xpath(".//w:fldChar[@w:fldCharType='begin']/@w:dirty") == ["true"]

    main_headings = _by_style(document, roles["heading_1"])
    assert [p.text for p in main_headings] == ["1 绪论", "2 分段模型与验证方案", "3 结果与讨论"]
    for heading in main_headings + _by_style(document, roles["bibliography_title"]) + _by_style(
        document, roles["acknowledgments_title"]
    ):
        assert heading.paragraph_format.page_break_before is None
        assert heading.style.paragraph_format.page_break_before is True
    important = ("摘要", "Abstract", "目录", "1 绪论", "参考文献", "致谢")
    assert [p.text for p in document.paragraphs if p.text in important] == list(important)
    keywords = _by_style(document, roles["keywords"])
    assert keywords[0].text.startswith("关键词：锂电池，")
    assert keywords[1].text.startswith("Keywords: lithium-ion battery, ")
    assert keywords[0].runs[0].style.name == roles["keywords_label_zh"]["style"]
    assert keywords[1].runs[0].style.name == roles["keywords_label_en"]["style"]


def test_build_numbering_and_cross_references(demo):
    document, data, _, profile = demo
    roles = profile["roles"]
    labels = data["labels"]
    assert data["errors"] == []
    assert {
        kind: [entry["number"] for entry in labels.values() if entry["type"] == kind]
        for kind in ("figure", "table", "equation")
    } == {
        "figure": ["图1-1", "图1-2", "图2-1", "图3-1"],
        "table": ["表2.1", "表2.2", "表3.1", "表3.2"],
        "equation": ["（2-1）", "（2-2）", "（2-3）", "（3-1）", "（3-2）"],
    }
    for kind in ("figure", "table"):
        captions = _by_style(document, roles[f"{kind}_caption"])
        separator = profile["numbering"]["label_separator"]
        assert [p.text.split(separator, 1)[0] for p in captions] == [
            entry["number"] for entry in labels.values() if entry["type"] == kind
        ]
    assert labels["sec:validation-window"]["number"] == "2.2"
    bookmarks = document._element.body.xpath(".//w:bookmarkStart/@w:name")
    targets = [entry["bookmark"] for entry in labels.values()]
    assert [name for name in bookmarks if name in targets] == targets
    assert set(bookmarks) == set(targets) | {reference["bookmark"] for reference in data["references"]}
    all_text = "\n".join(p.text for p in document.paragraphs)
    assert not any(marker in all_text for marker in ("@", "??", "{#"))
    assert all(reference in all_text for reference in ("如图1-1所示", "见表2.1", "由式（2-1）", "见2.2节"))


def test_build_tables_figures_and_equations(demo):
    document, _, folder, profile = demo
    roles = profile["roles"]
    section = document.sections[0]
    width = section.page_width - section.left_margin - section.right_margin
    width_twips = round(width / 635)
    assert len(document.tables) == 4
    for table in document.tables:
        xml = table._tbl
        assert table.style.name == roles["table_style"]["style"]
        assert xml.xpath("w:tblPr/w:jc/@w:val") == [profile["table"]["alignment"]]
        assert xml.xpath("w:tblPr/w:tblW/@w:w") == [str(width_twips)]
        assert sum(int(value) for value in xml.xpath("w:tblGrid/w:gridCol/@w:w")) == width_twips
        for side in ("left", "right", "insideV"):
            assert xml.xpath(f"w:tblPr/w:tblBorders/w:{side}/@w:val") == ["nil"]
        for side, width_key in (("top", "top_border_pt"), ("bottom", "bottom_border_pt")):
            assert xml.xpath(f"w:tblPr/w:tblBorders/w:{side}/@w:sz") == [str(round(profile["table"][width_key] * 8))]
        assert len(xml.xpath("w:tr/w:trPr/w:cantSplit")) == len(table.rows)
        assert not xml.xpath("w:tr/w:tc/w:tcPr/w:tcBorders/*[not(self::w:bottom)]")
        bottom_border = str(round(profile["table"]["header_border_pt"] * 8))
        assert xml.xpath("w:tr[1]/w:tc/w:tcPr/w:tcBorders/w:bottom/@w:sz") == [bottom_border] * len(table.columns)
        caption = xml.getprevious()
        assert caption.xpath("w:pPr/w:keepNext")
        for i, row in enumerate(table.rows):
            for cell in row.cells:
                assert cell.vertical_alignment.name.lower() == profile["table"]["cell_vertical_alignment"]
                for paragraph in cell.paragraphs:
                    assert paragraph.style.name == roles["table_body"]["style"]
                    assert paragraph.paragraph_format.keep_with_next is (i < len(table.rows) - 1)
                    assert paragraph.style.paragraph_format.line_spacing == 1
                    assert paragraph.style.element.xpath("w:pPr/w:ind/@w:firstLineChars") == ["0"]

    images = ("capacity-traces.png", "test-split.png", "reference-window.png", "prediction-errors.png")
    for shape, name, fraction in zip(document.inline_shapes, images, (0.65, 0.72, 0.65, 0.70), strict=True):
        assert shape.width == round(width * fraction)
        with Image.open(folder / "img" / name) as image:
            assert shape.width / shape.height == pytest.approx(image.width / image.height, rel=1e-5)
    for caption in _by_style(document, roles["figure_caption"]):
        picture = caption._p.getprevious()
        assert picture.xpath(".//w:drawing")
        assert document.styles[roles["figure"]["style"]].paragraph_format.keep_with_next

    equations = _by_style(document, roles["equation"])
    assert len(equations) == 6
    assert [p.text for p in equations] == ["\t（2-1）", "\t（2-2）", "\t（2-3）", "", "\t（3-1）", "\t（3-2）"]
    for paragraph in equations:
        math = paragraph._p.xpath("./m:oMath | ./m:oMathPara/m:oMath")[0]
        sizes = {int(size.get(qn("w:val"))) / 2 for size in math.iter(qn("w:sz"))}
        assert sizes == {roles["equation"]["size_pt"]}
        style = paragraph.style.element
        assert style.xpath("w:pPr/w:ind/@w:leftChars") == ["200"]
        assert style.xpath("w:pPr/w:tabs/w:tab[@w:val='right']/@w:pos") == [str(width_twips)]
        if paragraph.text:
            assert paragraph.paragraph_format.right_indent.pt > roles["equation_number"]["size_pt"]
            assert math.getnext().xpath("w:tab")
            assert paragraph.runs[-1].style.name == roles["equation_number"]["style"]
            assert paragraph.runs[-1].font.size.pt == roles["equation_number"]["size_pt"]
        else:
            assert paragraph._p.xpath("m:oMathPara/m:oMathParaPr/m:jc/@m:val") == [roles["equation"]["alignment"]]


def test_build_citations_and_bibliography_order(demo):
    document, _, folder, profile = demo
    roles = profile["roles"]
    entries = _by_style(document, roles["bibliography_entry"])
    bib = (folder / "refs.bib").read_text(encoding="utf-8")
    titles = dict(re.findall(r"(?sm)^@\w+\{([^,]+),.*?^\s+title\s*=\s*\{([^{}]+)\}", bib))
    assert len(titles) == 10
    cited = (
        key for path in sorted(folder.glob("*.md")) for key in
        re.findall(r"@([\w:-]+)", path.read_text(encoding="utf-8")) if key in titles
    )
    for i, (paragraph, key) in enumerate(zip(entries, dict.fromkeys(cited), strict=True), 1):
        assert paragraph.text.startswith(f"[{i}] ")
        assert titles[key] in paragraph.text
        assert "\t" not in paragraph.text
        assert paragraph._p.xpath("w:pPr/w:ind") == []
        assert paragraph.style.element.xpath("w:pPr/w:ind/@w:firstLineChars") == ["200"]
    cite_role = roles["citation"]
    citations = [
        run for paragraph in document.paragraphs for run in paragraph.runs if run.style.name == cite_role["style"]
    ]
    assert [run.text for run in citations[:3]] == ["[1]", "[2-4]", "[1,3]"]
    assert all(run.font.superscript and run.font.size.pt == cite_role["size_pt"] for run in citations)


def test_build_bad_manuscript_preserves_visible_undefined_reference(tmp_path):
    folder = _copy_fixture("demo-thesis-bad", tmp_path / "有内容问题的文稿")
    result = CliRunner().invoke(app, ["build", str(folder)])
    assert result.exit_code == 2, result.output
    assert len(result.output.splitlines()) == 1
    assert result.output.startswith("md2word: 内容问题 | 工具问题 0 | 内容问题 5 | 成稿 ")
    report = (folder / "build" / "检查报告.md").read_text(encoding="utf-8")
    assert "工具问题 0 项" in report.splitlines()[0] and "内容问题 5 项" in report.splitlines()[0]
    assert report.index("## 统计") > report.index("## 未能自动验证")
    rows = [line for line in report.splitlines() if line.startswith("- [ ] ")]
    assert len(rows) == 5
    assert all(re.match(r"- \[ \] .+\.md:[1-9]\d* \| .+ \| .+", row) for row in rows)
    assert any("给对应标题加 `{#sec:missing-window}`" in row for row in rows)
    for problem in ("关键词数量不符", "未定义的引用", "bib 中不存在的 key", "没有标签的图", "手写的标题编号"):
        assert problem in report
    document, data = _read_build(folder)
    page = document.sections[0]
    width = page.page_width - page.left_margin - page.right_margin
    default = yaml.safe_load(PROFILE_PATH.read_text(encoding="utf-8"))["figure"]["default_width"]
    assert document.inline_shapes[0].width == round(width * default)
    assert {"kind": "undefined_reference", "label": "sec:missing-window", "chapter": 1} in data["errors"]
    assert any("见??" in paragraph.text for paragraph in document.paragraphs)


def test_build_formula_numbering_can_be_read_back(demo, tmp_path):
    _, _, folder, _ = demo
    output = tmp_path / "反向文稿"
    assert convert(folder / "build" / "_stage2.docx", output) == 0
    content = "\n".join(path.read_text(encoding="utf-8") for path in output.glob("0[23]-*.md"))
    assert len(re.findall(r"(?m)^\$\$ \{#eq:", content)) == 5
    title = yaml.safe_load((folder / "meta.yaml").read_text(encoding="utf-8"))["title"]
    assert yaml.safe_load((output / "meta.yaml").read_text(encoding="utf-8"))["title"] == title


def test_build_rejects_pandoc_2(tmp_path, monkeypatch):
    folder = _copy_fixture("demo-thesis", tmp_path / "文稿")
    monkeypatch.setattr("md2word.build.run_pandoc", lambda *args: "pandoc 2.19.2\n")
    result = CliRunner().invoke(app, ["build", str(folder)])
    assert result.exit_code == 3
    assert "Pandoc 3.0 或以上版本" in result.output
    assert not (folder / "build").exists()


def test_saved_word_fields_and_checks(demo, tmp_path):
    _, _, folder, profile = demo
    output = folder / "build"
    title = yaml.safe_load((folder / "meta.yaml").read_text(encoding="utf-8"))["title"]
    final = output / f"{title}.docx"
    if not final.is_file():
        pytest.skip("这个环境通过 LibreOffice 仅导出 PDF。")
    report = (output / "检查报告.md").read_text(encoding="utf-8")
    assert "工具问题 0 项" in report and "内容问题 0 项" in report
    assert (output / f"{title}.pdf").is_file()
    assert (output / "pages" / "page-001.png").is_file()
    doc = Document(final)
    containers = [doc._element.body, *(part._element for section in doc.sections for part in (section.header, section.footer))]
    instructions = [(field, code) for root in containers for field, code in fields(root) if code.split()[:1] in (["TOC"], ["PAGE"])]
    assert len(instructions) == 5
    assert all(qn("w:dirty") not in field.attrib for field, _ in instructions)
    assert not doc.settings.element.xpath("w:updateFields")

    body = next(p for p in doc.paragraphs if p.text.startswith("循环试验通常"))
    from docx.shared import Pt
    body.runs[0].font.size = Pt(11)
    table = doc.tables[0]._tbl.tblPr
    borders = table.find(qn("w:tblBorders"))
    if borders is None:
        borders = element("tblBorders")
        table.insert_element_before(borders, "w:tblLayout", "w:tblLook")
    add(borders, "insideV", val="single", sz=8)
    damaged = tmp_path / "格式破坏样稿.docx"
    doc.save(damaged)
    result = CliRunner().invoke(app, ["check", str(damaged), "--template", str(PROFILE_PATH.parent),
                                      "--crossref", str(output / "crossref.json")])
    assert result.exit_code == 1, result.output
    assert "工具问题 2 项" in result.output
    assert "解析 DOCX 实际格式" in result.output and "整条命令总耗时" in result.output
    assert body.text[:20] in result.output
    assert f"| 字号（磅） | 11.0 | {profile['roles']['body']['size_pt']} |" in result.output
    assert "| 第 1 张表格 | 表格边框 insideV | single 1 磅 | 无 |" in result.output


def test_sync_sizes_round_trip(demo, tmp_path):
    _, _, built, _ = demo
    folder = _copy_fixture("demo-thesis", tmp_path / "待回写 文稿")
    originals = {path.name: path.read_bytes() for path in folder.glob("*.md")}
    subprocess.run(["git", "init", "--quiet"], cwd=folder, check=True, capture_output=True)
    subprocess.run(["git", "-c", "core.autocrlf=false", "add", "--", "."],
                   cwd=folder, check=True, capture_output=True)

    def output_docx(folder):
        title = yaml.safe_load((folder / "meta.yaml").read_text(encoding="utf-8"))["title"]
        final = folder / "build" / f"{title}.docx"
        return final if final.is_file() else folder / "build" / "_stage2.docx"

    def pictures_by_label(doc):
        return {shape._inline.find(qn("wp:docPr")).get("descr"): shape for shape in doc.inline_shapes}

    runner = CliRunner()
    original = output_docx(built)
    unchanged = runner.invoke(app, ["sync-sizes", str(original), str(folder), "--dry-run"])
    assert unchanged.exit_code == 0 and "预览 | 图片宽度变更 0 | 未匹配 0" in unchanged.output, unchanged.output

    edited = Document(original)
    section = edited.sections[-1]
    text_width = section.page_width - section.left_margin - section.right_margin
    pictures = pictures_by_label(edited)
    requested = {"md2word:fig:test-split": 50, "md2word:fig:reference-window": 95}
    assert set(pictures) == {
        "md2word:fig:capacity-traces", *requested, "md2word:fig:prediction-errors",
    }
    wanted = {}
    for label, percent in requested.items():
        shape = pictures[label]
        wanted[label] = round(text_width * percent / 100)
        shape.height = round(shape.height * wanted[label] / shape.width)
        shape.width = wanted[label]

    first = next(edited.inline_shapes[0]._inline.iterancestors(qn("w:p")))
    added = edited.add_picture(str(folder / "img" / "capacity-traces.png"))
    first.addprevious(next(added._inline.iterancestors(qn("w:p"))))
    adjusted = tmp_path / "图片已调整.docx"
    edited.save(adjusted)

    args = ["sync-sizes", str(adjusted), str(folder)]
    preview = runner.invoke(app, [*args, "--dry-run", "--verbose"])
    assert preview.exit_code == 0 and "预览 2 处" in preview.output, preview.output
    assert {path.name: path.read_bytes() for path in folder.glob("*.md")} == originals
    written = runner.invoke(app, args)
    assert written.exit_code == 0 and "已写回 | 图片宽度变更 2 | 未匹配 1" in written.output, written.output
    assert len(written.output.splitlines()) == 1
    for line in (
        "fig:test-split  72% → 50%  01-绪论.md:62",
        "fig:reference-window  65% → 95%  02-分段模型与验证方案.md:91",
        "第 1 张图", "请在 Markdown 中补上图片",
    ):
        assert line in preview.output

    expected = originals.copy()
    expected["01-绪论.md"] = expected["01-绪论.md"].replace(b"width=72%", b"width=50%")
    chapter = "02-分段模型与验证方案.md"
    expected[chapter] = expected[chapter].replace(b"{#fig:reference-window width=65%}", b"{#fig:reference-window width=95%}")
    assert {path.name: path.read_bytes() for path in folder.glob("*.md")} == expected
    diff = subprocess.run(["git", "-c", "core.autocrlf=false", "diff", "--unified=0"], cwd=folder,
                          check=True, capture_output=True).stdout.splitlines()
    assert len([line for line in diff if line.startswith(b"+![")]) == 2
    assert len([line for line in diff if line.startswith(b"-![")]) == 2
    repeated = runner.invoke(app, args)
    assert repeated.exit_code == 0 and "已写回 | 图片宽度变更 0 | 未匹配 1" in repeated.output, repeated.output

    rebuilt = runner.invoke(app, ["build", str(folder), "--verbose"])
    assert rebuilt.exit_code == 0, rebuilt.output
    assert "检查报告" in rebuilt.output and "整条命令总耗时" in rebuilt.output
    pictures = pictures_by_label(Document(output_docx(folder)))
    for label, width in wanted.items():
        assert pictures[label].width == pytest.approx(width, abs=Twips(1))
