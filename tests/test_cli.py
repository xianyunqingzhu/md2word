import subprocess
import sys
import sysconfig
from pathlib import Path
from unittest.mock import Mock

import pytest
import yaml
from typer.testing import CliRunner

from md2word import templates as template_packages
from md2word.cli import app


def test_help_lists_commands(tmp_path):
    executable = "md2word.exe" if sys.platform == "win32" else "md2word"
    cli = Path(sysconfig.get_path("scripts")) / executable
    result = subprocess.run([str(cli), "--help"], cwd=tmp_path, capture_output=True)

    assert result.returncode == 0, result.stderr
    commands = (b"templates", b"new", b"build", b"check", b"from-docx", b"lint", b"sync-sizes",
                b"make-reference", b"convert-doc")
    for command in commands:
        assert command in result.stdout


def test_templates_lists_only_ready_packages(tmp_path, monkeypatch):
    monkeypatch.setattr(template_packages, "TEMPLATES_DIR", tmp_path)
    ready = tmp_path / "华理毕业论文"
    incomplete = tmp_path / "missing-reference"
    (tmp_path / "样例").mkdir()
    for folder in (ready, incomplete):
        folder.mkdir()
        (folder / "profile.yaml").write_text(
            "description: 用于测试的模板\nbibliography:\n  csl: style.csl\n", encoding="utf-8",
        )
        (folder / "style.csl").touch()
    (ready / "reference.docx").touch()

    result = CliRunner().invoke(app, ["templates"])

    assert result.exit_code == 0, result.output
    assert result.output.strip() == "华理毕业论文  用于测试的模板"


@pytest.mark.parametrize("existing_directory", [False, True], ids=["华理毕业论文-新目录", "华理毕业论文-空目录"])
def test_new_writes_manuscript_without_overwriting(tmp_path, existing_directory):
    output = tmp_path / "实验文稿"
    if existing_directory:
        output.mkdir()
    runner = CliRunner()
    command = ["new", str(output), "--template", "华理毕业论文"]

    result = runner.invoke(app, command)

    assert result.exit_code == 0, result.output
    assert {item.name for item in output.iterdir()} == {
        "meta.yaml", "00-摘要.md", "01-绪论.md", "99-致谢.md", "refs.bib", "img",
    }
    assert yaml.safe_load((output / "meta.yaml").read_text(encoding="utf-8")) == {
        "template": "华理毕业论文", "title": "", "title-en": "", "author": "",
    }
    assert (output / "refs.bib").read_bytes() == b""
    assert list((output / "img").iterdir()) == []

    chapter = output / "01-绪论.md"
    chapter.write_text("# 绪论\n\n用户写好的段落。\n", encoding="utf-8")
    snapshot = chapter.read_bytes()
    result = runner.invoke(app, command)
    assert result.exit_code == 3
    assert chapter.read_bytes() == snapshot


def test_new_missing_template_leaves_target_absent(tmp_path):
    output = tmp_path / "文稿"
    result = CliRunner().invoke(app, ["new", str(output), "--template", "missing-template"])

    assert result.exit_code == 3
    assert "找不到模板包 missing-template" in result.output
    assert not output.exists()


def test_sync_sizes_requires_docx(tmp_path):
    result = CliRunner().invoke(app, ["sync-sizes", str(tmp_path / "文稿.docx"), str(tmp_path)])

    assert result.exit_code == 3
    assert "找不到 Word 文件" in result.output


def test_make_reference_requires_profile(tmp_path):
    result = CliRunner().invoke(app, ["make-reference", str(tmp_path)])

    assert result.exit_code == 3
    assert "找不到模板配置" in result.output
    assert list(tmp_path.iterdir()) == []


def test_convert_doc_keeps_existing_output(tmp_path):
    source = tmp_path / "文稿.doc"
    source.touch()
    output = source.with_suffix(".docx")
    output.write_bytes(b"existing")

    result = CliRunner().invoke(app, ["convert-doc", str(source)])

    assert result.exit_code == 3
    assert "已存在" in result.output
    assert output.read_bytes() == b"existing"


def test_convert_doc_quits_word_if_save_fails(tmp_path, monkeypatch):
    win32_client = pytest.importorskip("win32com.client")
    source = tmp_path / "文稿.doc"
    source.touch()
    word = Mock()
    document = word.Documents.Open.return_value
    document.SaveAs2.side_effect = OSError("保存失败")
    monkeypatch.setattr(win32_client, "DispatchEx", Mock(return_value=word))

    result = CliRunner().invoke(app, ["convert-doc", str(source)])

    assert result.exit_code == 3
    assert "保存失败" in result.output
    document.Close.assert_called_once_with(SaveChanges=0)
    word.Quit.assert_called_once_with(SaveChanges=0)
    assert list(tmp_path.iterdir()) == [source]
