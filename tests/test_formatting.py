from io import BytesIO
from pathlib import Path
from types import SimpleNamespace

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn
from docx.shared import Emu, Inches, Pt
from PIL import Image
import pymupdf
import yaml

from md2word.check.document import Manuscript
from md2word.check.formatting import Formatting
from md2word.check.objects import image_dpi
from md2word.check.pdf import inspect as inspect_pdf
from md2word.check.report import Report
from md2word.ooxml import add, element
from md2word.postprocess.tables import apply as apply_tables


TEMPLATE = Path(__file__).resolve().parents[1] / "templates" / "ecust-thesis"


def test_actual_format_follows_both_style_chains_and_direct_format():
    doc = Document()
    defaults = doc.styles.element.xpath("w:docDefaults/w:rPrDefault/w:rPr")[0]
    for fonts in defaults.findall(qn("w:rFonts")):
        defaults.remove(fonts)
    add(defaults, "rFonts", ascii="Times New Roman", hAnsi="Times New Roman", eastAsia="宋体")
    parent = doc.styles.add_style("父段落", WD_STYLE_TYPE.PARAGRAPH)
    parent.font.size = Pt(12)
    parent.font.bold = True
    parent.paragraph_format.line_spacing = 1.25
    parent.paragraph_format.space_after = Pt(5)
    add(parent.element.get_or_add_pPr(), "ind", left=200, firstLineChars=200)
    child = doc.styles.add_style("子段落", WD_STYLE_TYPE.PARAGRAPH)
    child.base_style = parent
    child.paragraph_format.keep_with_next = True
    child.paragraph_format.space_before = Pt(12)
    char_base = doc.styles.add_style("父字符", WD_STYLE_TYPE.CHARACTER)
    char_base.font.name = "Arial"
    char_child = doc.styles.add_style("子字符", WD_STYLE_TYPE.CHARACTER)
    char_child.base_style = char_base
    char_child.font.superscript = True

    paragraph = doc.add_paragraph(style=child)
    paragraph.paragraph_format.page_break_before = True
    normal = paragraph.add_run("正文")
    run = paragraph.add_run("引文", style=char_child)
    run.font.size = Pt(11)
    run.font.bold = False
    format = Formatting(doc)
    values = format.paragraph(paragraph._p)
    assert values["first_line_chars"] == 2
    assert values["left_indent_pt"] == 10
    assert values["line_spacing"] == 1.25
    assert (values["space_before_pt"], values["space_after_pt"]) == (12, 5)
    assert values["page_break_before"] and values["keep_with_next"]
    inherited = format.run(paragraph._p, normal._r)
    assert inherited["size_pt"] == 12 and inherited["bold"]
    actual = format.run(paragraph._p, run._r)
    assert actual["font_east_asia"] == "宋体"
    assert actual["font_latin"] == actual["font_hansi"] == "Arial"
    assert actual["size_pt"] == 11 and not actual["bold"]
    assert actual["vertical_align"] == "superscript" and actual["underline"] == "none"


def test_image_dpi_reads_dimensions_with_legacy_jpeg_exif():
    source = BytesIO()
    exif = Image.Exif()
    exif[0x010E] = "legacy label"
    Image.new("RGB", (200, 100)).save(source, format="JPEG", exif=exif)
    doc = Document()
    drawing = doc.add_picture(source, width=Inches(1))._inline
    relation = drawing.xpath(".//a:blip/@r:embed")[0]
    clean = source.getvalue()
    legacy = clean.replace(b"legacy label", b"\xca\xc0gacy label", 1)
    assert legacy != clean
    doc.part.related_parts[relation]._blob = legacy
    report = Report()
    image_dpi(SimpleNamespace(document=doc, profile={"figure": {"min_dpi": 150}}, report=report))
    assert report.passed == 1 and not report.content


def test_bookmark_closed_before_text_does_not_turn_body_into_a_caption():
    profile = yaml.safe_load((TEMPLATE / "profile.yaml").read_text(encoding="utf-8"))
    doc = Document(TEMPLATE / "reference.docx")
    caption = doc.add_paragraph("表1.1 实验参数", style=profile["roles"]["table_caption"]["style"])
    start = element("bookmarkStart", id=12)
    start.set(qn("w:name"), "table-mark")
    caption._p.insert(1, start)
    cell = doc.add_table(rows=1, cols=1).cell(0, 0)
    cell.text = "采样条件"
    cell.paragraphs[0].style = profile["roles"]["table_body"]["style"]
    following = doc.add_paragraph("表1.1 中列出了实验参数。", style=profile["roles"]["body"]["style"])
    following._p.insert(1, element("bookmarkEnd", id=12))
    report = Report()
    manifest = {"labels": {"tbl:param": {"type": "table", "bookmark": "table-mark"}}}
    manuscript = Manuscript(doc, profile, report, manifest)
    assert manuscript.paragraphs[-1].role == "body"
    assert not report.tools


def test_table_cell_styling_uses_profile_even_for_bold_source_text():
    profile = yaml.safe_load((TEMPLATE / "profile.yaml").read_text(encoding="utf-8"))
    doc = Document(TEMPLATE / "reference.docx")
    cell = doc.add_table(rows=1, cols=1).cell(0, 0)
    run = cell.paragraphs[0].add_run("原稿表头")
    run.bold = True
    section = doc.sections[0]
    width = Emu(section.page_width - section.left_margin - section.right_margin)
    apply_tables(doc, profile, width)
    actual = Formatting(doc).run(cell.paragraphs[0]._p, run._r)
    assert actual["bold"] == profile["roles"]["table_body"]["bold"]


def test_pdf_tables_match_multiline_cells_in_word_drawing_order(tmp_path):
    profile = yaml.safe_load((TEMPLATE / "profile.yaml").read_text(encoding="utf-8"))
    doc = Document(TEMPLATE / "reference.docx")
    doc.add_paragraph("Sample table", style=profile["roles"]["table_caption"]["style"])
    table = doc.add_table(rows=2, cols=2)
    table.cell(0, 0).text = "Left"
    table.cell(0, 1).text = "Right"
    table.cell(1, 0).text = "First line\nSecond line"
    table.cell(1, 1).text = "Other cell"
    for row in table.rows:
        for cell in row.cells:
            cell.paragraphs[0].style = profile["roles"]["table_body"]["style"]
    path = tmp_path / "表格.pdf"
    with pymupdf.open() as pdf:
        page = pdf.new_page()
        for x, y, text in ((95, 110, "Sample table"), (95, 140, "Left"), (285, 140, "Right"),
                           (95, 160, "First line"), (95, 176, "Second line"), (285, 160, "Other cell")):
            page.insert_text((x, y), text)
        pdf.save(path)
    report = Report()
    inspect_pdf(path, Manuscript(doc, profile, report, None), [], updated=False)
    assert not report.tools and not report.unverified
    assert report.passed == 2


def test_pdf_reports_formula_number_past_right_margin(tmp_path):
    profile = yaml.safe_load((TEMPLATE / "profile.yaml").read_text(encoding="utf-8"))
    doc = Document(TEMPLATE / "reference.docx")
    doc.add_paragraph("（1-27）", style=profile["roles"]["equation"]["style"])
    path = tmp_path / "超宽公式.pdf"
    with pymupdf.open() as pdf:
        page = pdf.new_page()
        page.insert_text((525, 130), "(1-27)", fontsize=profile["roles"]["equation_number"]["size_pt"])
        pdf.save(path)
    report = Report()
    inspect_pdf(path, Manuscript(doc, profile, report, None), [], updated=False)
    assert len(report.tools) == 1
    failure = report.tools[0]
    assert "右边沿" in failure.item and failure.actual > 1
