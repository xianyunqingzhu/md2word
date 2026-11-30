from pathlib import Path
from tempfile import TemporaryDirectory

import yaml
from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.opc.constants import RELATIONSHIP_TYPE
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

from .ooxml import add as _add
from .ooxml import border, table_borders


STYLE_TYPES = {
    "paragraph": WD_STYLE_TYPE.PARAGRAPH,
    "character": WD_STYLE_TYPE.CHARACTER,
    "table": WD_STYLE_TYPE.TABLE,
}
WORD_BUILTINS = {"TOC 1", "TOC 2", "TOC 3", "Bibliography", "Hyperlink"}


def _apply_run(properties, role):
    for child in list(properties):
        properties.remove(child)

    fonts = {}
    if "font_east_asia" in role:
        fonts["eastAsia"] = role["font_east_asia"]
    if "font_latin" in role:
        latin = role["font_latin"]
        fonts.update(ascii=latin, hAnsi=latin, cs=latin)
    if fonts:
        if any(not isinstance(name, str) or not name.strip() or ";" in name for name in fonts.values()):
            raise ValueError("每个字形类别须指定一个字体名称。")
        _add(properties, "rFonts", **fonts)
    if "bold" in role:
        _add(properties, "b", val=int(role["bold"]))
        _add(properties, "bCs", val=int(role["bold"]))
    if "color" in role:
        _add(properties, "color", val=role["color"])
    if "character_spacing_pt" in role:
        _add(properties, "spacing", val=Pt(role["character_spacing_pt"]).twips)
    if "size_pt" in role:
        half_points = round(role["size_pt"] * 2)
        _add(properties, "sz", val=half_points)
        _add(properties, "szCs", val=half_points)
    if "underline" in role:
        _add(properties, "u", val=role["underline"])
    if "vertical_align" in role:
        _add(properties, "vertAlign", val=role["vertical_align"])


def _apply_paragraph(properties, role, text_width):
    for child in list(properties):
        properties.remove(child)

    _add(properties, "keepNext", val=int(role["keep_with_next"]))
    _add(properties, "keepLines", val=int(role["keep_lines"]))
    _add(properties, "pageBreakBefore", val=int(role["page_break_before"]))
    if "bottom_border" in role:
        border = role["bottom_border"]
        borders = _add(properties, "pBdr")
        _add(borders, "bottom", val=border["style"], sz=round(border["width_pt"] * 8),
             space=border["space_pt"], color=border["color"])
    if "right_tab" in role:
        _add(_add(properties, "tabs"), "tab", val="right", pos=text_width, leader=role["right_tab"])
    _add(properties, "spacing", before=Pt(role["space_before_pt"]).twips,
         after=Pt(role["space_after_pt"]).twips, line=round(role["line_spacing"] * 240),
         lineRule="auto")
    indents = {
        "left": Pt(role["left_indent_pt"]).twips,
        "right": Pt(role["right_indent_pt"]).twips,
    }
    first_line = round(role["first_line_chars"] * 100)
    indents["firstLineChars" if first_line >= 0 else "hangingChars"] = abs(first_line)
    if "left_indent_chars" in role:
        indents["leftChars"] = round(role["left_indent_chars"] * 100)
    _add(properties, "ind", **indents)
    alignment = role["alignment"]
    _add(properties, "jc", val="both" if alignment == "justify" else alignment)
    if "outline_level" in role:
        _add(properties, "outlineLvl", val=role["outline_level"] - 1)


def _apply_table(style, table):
    properties = _add(style, "tblPr")
    _add(properties, "jc", val=table["alignment"])
    table_borders(_add(properties, "tblBorders"), table)

    _add(_add(style, "trPr"), "cantSplit", val=int(not table["allow_split"]))
    _add(_add(style, "tcPr"), "vAlign", val=table["cell_vertical_alignment"])
    first_row = _add(style, "tblStylePr", type="firstRow")
    cell_borders = _add(_add(first_row, "tcPr"), "tcBorders")
    border(cell_borders, "bottom", table["header_border_pt"], table["border_color"])


def _configure(document, profile):
    section = document.sections[0]
    page = profile["page"]
    for field, key in (
        ("page_width", "width_cm"), ("page_height", "height_cm"),
        ("top_margin", "top_cm"), ("bottom_margin", "bottom_cm"),
        ("left_margin", "left_cm"), ("right_margin", "right_cm"),
        ("header_distance", "header_cm"), ("footer_distance", "footer_cm"),
    ):
        setattr(section, field, Cm(page[key]))
    if (grid := section._sectPr.find(qn("w:docGrid"))) is not None:
        section._sectPr.remove(grid)
    if "columns" in page:
        section._sectPr.find(qn("w:cols")).set(qn("w:num"), str(page["columns"]))
    text_width = section.page_width.twips - section.left_margin.twips - section.right_margin.twips

    styles = document.styles
    defaults = styles.element.find(qn("w:docDefaults"))
    _apply_run(defaults.find(f"{qn('w:rPrDefault')}/{qn('w:rPr')}"), profile["defaults"]["run"])
    _apply_paragraph(
        defaults.find(f"{qn('w:pPrDefault')}/{qn('w:pPr')}"),
        profile["defaults"]["paragraph"], text_width,
    )
    for role in profile["roles"].values():
        style_type = STYLE_TYPES[role.get("type", "paragraph")]
        for name in (role["style"], *role.get("aliases", ())):
            style = styles[name] if name in styles else styles.add_style(name, style_type, builtin=name in WORD_BUILTINS)
            if style.type != style_type:
                raise ValueError(f"样式 {name} 的类型与 profile 不一致。")
            if style_type == WD_STYLE_TYPE.PARAGRAPH and name != "Normal":
                style.base_style = styles["Normal"]
            if style_type != WD_STYLE_TYPE.CHARACTER:
                _apply_paragraph(style.element.get_or_add_pPr(), role, text_width)
            _apply_run(style.element.get_or_add_rPr(), role)
            if style_type == WD_STYLE_TYPE.TABLE:
                _apply_table(style.element, profile["table"])

    # Pandoc 自建列表编号。参考文档移除空白模板自带的列表和旧样式副本。
    for numbering in styles.element.xpath(".//w:numPr"):
        numbering.getparent().remove(numbering)
    for relation in list(document.part.rels.values()):
        if relation.reltype == RELATIONSHIP_TYPE.NUMBERING or relation.target_ref == "stylesWithEffects.xml":
            document.part.drop_rel(relation.rId)


def generate(template: Path) -> Path:
    """从 profile 生成参考文档，并在写完之后替换旧文件。"""
    profile_path = template.resolve() / "profile.yaml"
    try:
        profile = yaml.safe_load(profile_path.read_text(encoding="utf-8-sig"))
    except FileNotFoundError as error:
        raise FileNotFoundError(f"找不到模板配置 {profile_path}。") from error
    except yaml.YAMLError as error:
        raise ValueError(f"无法读取模板配置 {profile_path}：{error}") from error

    document = Document()
    try:
        _configure(document, profile)
    except (AttributeError, KeyError, TypeError, ValueError) as error:
        raise ValueError(f"模板配置 {profile_path} 无效：{error}") from error

    output = profile_path.with_name("reference.docx")
    with TemporaryDirectory(prefix="md2word-", dir=output.parent) as temp_dir:
        staged = Path(temp_dir) / output.name
        document.save(staged)
        staged.replace(output)
    return output
