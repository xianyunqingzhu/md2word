from pathlib import Path
from shutil import copytree, ignore_patterns

import pytest
import yaml
from docx import Document
from typer.testing import CliRunner

from md2word.cli import app


FIXTURES = Path(__file__).parent / "fixtures"
CASES = [
    pytest.param("proposal", "华理开题报告", "缺少必需章节", "进度安排", id="华理开题报告"),
    pytest.param("translation", "华理文献翻译", "译文缺少 front matter 字段", "source", id="华理文献翻译"),
    pytest.param("journal", "华理学报", "缺少英文题注", "tbl:first", id="华理学报"),
]


@pytest.mark.parametrize("fixture,package,issue,detail", CASES)
@pytest.mark.parametrize("bad", [False, True], ids=["正常", "故意缺项"])
def test_package_builds_and_reports_content_issues(tmp_path, fixture, package, issue, detail, bad):
    folder = copytree(FIXTURES / (f"demo-{fixture}" + ("-bad" if bad else "")),
                      tmp_path / package, ignore=ignore_patterns("build"))
    result = CliRunner().invoke(app, ["build", str(folder)])
    report_file = folder / "build/检查报告.md"
    assert report_file.is_file(), result.output
    report = report_file.read_text(encoding="utf-8")
    assert result.exit_code == (2 if bad else 0), report
    assert "工具问题 0 项" in report
    if bad:
        assert "内容问题 1 项" in report and f"| {issue}（{detail}） |" in report
        assert "- [ ] " in report and ".md:" in report
        return

    doc = Document(folder / "build/_stage2.docx")
    paragraphs = [p.text for p in doc.paragraphs if p.text.strip()]
    if fixture == "proposal":
        assert paragraphs[:4] == ["测量流程\n开题示例", "示例班级 示例作者（DEMO-001）",
                                 "摘要：本文以虚构样本研究不同记录间隔下的测量误差。", "关键词：测量误差，样本记录，标定方法"]
        assert doc.sections[0].header.paragraphs[0].text.startswith("测量流程 开题示例（开题报告）")
        assert [p.text for p in doc.paragraphs if p.style.name == "Heading 1"] == [
            "1 研究背景", "2 文献综述", "3 技术路线", "4 进度安排",
        ]
        assert paragraphs[-2] == "5 参考文献"
    elif fixture == "translation":
        assert len(doc.sections) == 2
        assert sum(p.startswith("本文译自：") for p in paragraphs) == 2
        assert "Fictional Measurements for Template Tests" in next(p for p in paragraphs if p.startswith("本文译自："))
    else:
        assert paragraphs[:4] == ["DOI：示例 DOI", "虚构测量的记录方法", "示例甲*，示例乙", "(示例工程学院，示例市)"]
        assert paragraphs[-8:-2] == [
            "Recording Fictional Measurements", "EXAMPLE Jia, EXAMPLE Yi", "(Example Engineering School, Example City)",
            "Abstract: This sample illustrates the measurement and recording procedure[2].", "Key words: measurement, recording", "参考文献：",
        ]
        assert "等" in paragraphs[-2] and "et al" in paragraphs[-1]
        assert "Table 2 Second measurement" in paragraphs and "Figure 2 Recorded results" in paragraphs


@pytest.mark.parametrize("fixture,package,_issue,_detail", CASES)
def test_new_uses_package_fields(tmp_path, fixture, package, _issue, _detail):
    folder = tmp_path / "新文稿"
    result = CliRunner().invoke(app, ["new", str(folder), "--template", package])
    assert result.exit_code == 0, result.output
    metadata = yaml.safe_load((folder / "meta.yaml").read_text(encoding="utf-8"))
    assert metadata["template"] == package
    if fixture == "journal":
        assert {"doi", "clc", "doc-code", "affiliation", "affiliation-en", "title-en", "author-en", "corresponding"} <= metadata.keys()
        assert metadata["doc-code"] == "A"
    elif fixture == "translation":
        assert "source:" in (folder / "01-译文.md").read_text(encoding="utf-8")
    else:
        assert {"class", "student-id"} <= metadata.keys()
        assert "# 进度安排" in (folder / "04-进度安排.md").read_text(encoding="utf-8")
