from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from docx.shared import Emu

from md2word.sync_sizes import sync


def test_writes_width_only_in_the_real_figure_and_normalizes_line_endings(tmp_path):
    fixture = Path(__file__).parent / "fixtures" / "demo-thesis"
    (tmp_path / "meta.yaml").write_bytes((fixture / "meta.yaml").read_bytes())
    manuscript = tmp_path / "01-绪论.md"
    before = (
        "\ufeff# 绪论\r\n\r\n~~~markdown\r\n"
        "![示例](img/capacity-traces.png){#fig:capacity-traces width=99%}\r\n"
        "~~~\r\n\r\n"
        "![测试 [A]\r\n的图](img/capacity-traces.png){#fig:capacity-traces  "
        "title=\"保留花括号{测试}和 width=75%\"\r\n  width='72%'  }  "
    ).encode()
    manuscript.write_bytes(before)

    document = Document()
    section = document.sections[0]
    text_width = section.page_width - section.left_margin - section.right_margin
    picture = document.add_picture(str(fixture / "img" / "capacity-traces.png"), width=Emu(text_width * 5 // 8))
    picture._inline.find(qn("wp:docPr")).set("descr", "md2word:fig:capacity-traces")
    edited = tmp_path / "宽度修改.docx"
    document.save(edited)

    changes, unmatched = sync(edited, tmp_path)
    assert not unmatched and len(changes) == 1
    assert (changes[0].line, changes[0].old, changes[0].new) == (7, "72%", "65%")
    assert manuscript.read_bytes() == before.replace(b"width='72%'", b"width='65%'").replace(b"\r\n", b"\n")
