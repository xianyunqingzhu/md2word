from pathlib import Path
from shutil import copyfile

import pytest
import yaml
from docx import Document
from typer.testing import CliRunner

from md2word import templates
from md2word.check.checker import _crossref_issues
from md2word.check.lint import SourceLocations, lint
from md2word.check.report import Report
from md2word.cli import app
from md2word.manuscript import bibliography_keys
from md2word.reference import generate


ROOT = Path(__file__).resolve().parents[1]
THESIS = ROOT / "templates" / "华理毕业论文"


@pytest.fixture
def manuscript(tmp_path, monkeypatch):
    profile = yaml.safe_load((THESIS / "profile.yaml").read_text(encoding="utf-8"))
    profile["front_matter"] = []
    profile["back_matter"] = ["bibliography"]
    profile["sections"] = [rule for rule in profile["sections"] if rule["id"] in ("body", "bibliography")]
    folder = tmp_path / "文稿"
    folder.mkdir()
    (folder / "meta.yaml").write_text("template: 测试包\ntitle: 测试稿\nauthor: 示例甲*\n", encoding="utf-8")
    copyfile(ROOT / "tests/fixtures/demo-thesis/refs.bib", folder / "refs.bib")
    package = tmp_path / "templates" / "测试包"
    package.mkdir(parents=True)
    copyfile(THESIS / profile["bibliography"]["csl"], package / profile["bibliography"]["csl"])
    monkeypatch.setattr(templates, "TEMPLATES_DIR", package.parent)
    return profile, folder, package


def _build(manuscript, expected=0):
    profile, folder, package = manuscript
    (package / "profile.yaml").write_text(yaml.safe_dump(profile, allow_unicode=True), encoding="utf-8")
    generate(package)
    result = CliRunner().invoke(app, ["build", str(folder)])
    report_path = folder / "build/检查报告.md"
    report = report_path.read_text(encoding="utf-8") if report_path.exists() else result.output
    assert result.exit_code == expected, report
    return Document(folder / "build/_stage2.docx"), report


def test_matter_bilingual_document_numbering_and_run_in(manuscript):
    profile, folder, _ = manuscript
    roles = profile["roles"]
    roles["heading_3_inline"] = {**roles["keywords_label_zh"], "style": "行内标题", "bold": True}
    roles["heading_3"].update(run_in=True, run_in_role="heading_3_inline", run_in_separator="　")
    roles["introduction"] = {**roles["body"], "style": "引言段", "aliases": [], "run_in": True,
                             "run_in_role": "heading_3_inline", "run_in_separator": "："}
    roles["corresponding_mark"] = {**roles["citation"], "size_pt": 12, "style": "通讯标记"}
    roles["author_line"] = {**roles["body"], "style": "作者行", "aliases": []}
    roles["translation_title"] = {**roles["title"], "style": "英文题名"}
    roles["figure_caption_en"] = {**roles["figure_caption"], "style": "英文图题"}
    roles["table_caption_en"] = {**roles["table_caption"], "style": "英文表题"}
    roles["bibliography_title"]["page_break_before"] = False
    roles["heading_1"]["page_break_before"] = False
    profile["front_matter"] = [
        {"id": "title", "role": "title", "text": "{title}"},
        {"id": "author", "role": "author_line", "text": "{author}", "superscript_marker": "*",
         "marker_role": "corresponding_mark"},
    ]
    profile["back_matter"] = [{"id": "title_en", "role": "translation_title", "text": "English title"}, "bibliography"]
    profile["numbering"].update(scope="document", figure="图{n}", table="表{n}", equation="({n})",
                                unnumbered_heading="引言", unnumbered_role="introduction")
    profile["caption"] = {"bilingual": True, "figure_en": "Figure {n}", "table_en": "Table {n}"}
    profile["bibliography"]["numbered"] = True
    (folder / "img").mkdir()
    copyfile(ROOT / "tests/fixtures/demo-thesis/img/test-split.png", folder / "img/example.png")
    first = """# 引言

本文介绍试验流程。

# 方法

## 采样

### 条件

测量结果见[@tbl:first]。

![数据示意](img/example.png){#fig:example width=40% en="Sample data"}

: 第一次测量 {#tbl:first en="First trial"}

| 名称 | 数值 |
| --- | --- |
| A | 1 |

$$
x = 1
$$ {#eq:first}
"""
    second = """# 结果

汇总数据见[@tbl:second]。

: 第二次测量 {#tbl:second en="Second trial"}

| 名称 | 数值 |
| --- | --- |
| B | 2 |

$$
x = 2
$$ {#eq:second}
"""
    key = sorted(bibliography_keys(folder))[0]
    (folder / "01-方法.md").write_text(first, encoding="utf-8")
    (folder / "02-结果.md").write_text(second + f"\n已有记录[@{key}]。\n", encoding="utf-8")
    document, _ = _build(manuscript)
    paragraphs = [p for p in document.paragraphs if p.text]
    texts = [p.text for p in paragraphs]
    assert texts[:3] == ["测试稿", "示例甲*", "引言：本文介绍试验流程。"]
    assert paragraphs[1].runs[-1].style.name == "通讯标记"
    assert "1.1.1 条件　测量结果见表1。" in texts
    assert [t for t in texts if t.startswith(("图", "表", "Figure", "Table", "\t("))] == [
        "图1 数据示意", "Figure 1 Sample data", "表1 第一次测量", "Table 1 First trial", "\t(1)",
        "表2 第二次测量", "Table 2 Second trial", "\t(2)",
    ]
    assert texts[-3:-1] == ["English title", "3 参考文献"]


def test_lint_checks_missing_and_reordered_chapters(manuscript):
    profile, folder, _ = manuscript
    profile["required_chapters"] = ["研究背景", "技术路线", "参考文献"]
    profile["bibliography"]["numbered"] = True
    chapter = folder / "01-正文.md"
    chapter.write_text("# 研究背景\n", encoding="utf-8")
    issue, = lint(folder, profile=profile)
    assert (issue.kind, issue.detail) == ("缺少必需章节", "技术路线")
    assert "新建 `02-技术路线.md`" in issue.fix
    chapter.write_text("# 技术路线\n\n# 研究背景\n", encoding="utf-8")
    assert [i.kind for i in lint(folder, profile=profile)] == ["章节顺序不符"]


def test_crossref_issues_point_to_markdown_definition_and_reference(manuscript):
    profile, folder, _ = manuscript
    chapter = folder / "01-正文.md"
    chapter.write_text("# 方法 {#sec:method}\n\n## 重复定义 {#sec:method}\n\n见[@sec:extra]。\n\n"
                       "## 附注 {#sec:extra .unnumbered}\n", encoding="utf-8", newline="\n")
    locations = SourceLocations()
    assert not lint(folder, profile=profile, locations=locations)
    report = Report()
    _crossref_issues(report, [
        {"kind": "duplicate_label", "label": "sec:method", "chapter": 1},
        {"kind": "unnumbered_reference", "label": "sec:extra", "chapter": 1},
    ], locations)
    duplicate, reference = report.content
    assert (duplicate.file, duplicate.line) == (chapter.name, 3)
    assert "{#sec:method-2}" in duplicate.fix and "@sec:method-2" in duplicate.fix
    assert (reference.file, reference.line) == (chapter.name, 5) and ".unnumbered" in reference.fix


def test_subdocuments_have_independent_headers_and_continuous_pages(manuscript):
    profile, folder, _ = manuscript
    roles = profile["roles"]
    roles["translation_author"] = {**roles["body"], "style": "译文作者", "aliases": []}
    roles["translation_source"] = {**roles["body"], "style": "译文出处", "aliases": [], "text": "本文译自："}
    profile["subdocuments"] = {"title_role": "title", "author_role": "translation_author", "source_role": "translation_source"}
    profile["sections"][0]["header_suffix"] = "（文献翻译）"
    key = sorted(bibliography_keys(folder))[0]
    (folder / "01-译文.md").write_text(
        f"---\ntitle: 第一篇\nauthor-info: Example A\nsource: {key}\n---\n\n# 方法\n\n第一段。\n", encoding="utf-8",
    )
    (folder / "02-译文.md").write_text(
        "---\ntitle: 第二篇\nauthor-info: Example B\n---\n\n# 测量\n\n第二段。\n", encoding="utf-8",
    )
    roles["heading_1"]["page_break_before"] = False
    document, report = _build(manuscript, expected=2)
    assert "- [ ] 02-译文.md:1 | 译文缺少 front matter 字段（source） |" in report
    assert [section.header.paragraphs[0].text for section in document.sections] == [
        "第一篇（文献翻译）\t", "第二篇（文献翻译）\t",
    ]
    assert [section._sectPr.xpath("w:pgNumType/@w:start") for section in document.sections] == [["1"], []]
    sources = [p.text for p in document.paragraphs if p.style.name == "译文出处"]
    assert sources[0].startswith("本文译自：") and len(sources[0]) > len(sources[1])
    assert sources[1] == "本文译自："
    assert [p.text for p in document.paragraphs if p.style.name == "Heading 1"] == ["1 方法", "1 测量"]
