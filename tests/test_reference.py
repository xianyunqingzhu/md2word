from pathlib import Path
from shutil import copyfile
from zipfile import ZipFile

import pytest
import yaml
from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn
from lxml import etree
from typer.testing import CliRunner

from md2word.cli import app


TEMPLATE = Path(__file__).resolve().parents[1] / "templates" / "华理毕业论文"
SOURCE_FILES = {
    "华理毕业论文": "论文格式模板.docx",
    "华理开题报告": "附件2：开题报告和文献翻译格式模板.docx",
    "华理文献翻译": "附件2：开题报告和文献翻译格式模板.docx",
    "华理学报": "书写模板+-+华理学报版式要求.docx",
}
INLINE_CONTEXT = {
    "keywords_label_zh": "keywords",
    "keywords_label_en": "keywords",
    "keywords_content": "keywords",
    "equation_number": "equation",
    "citation": "body",
    "hyperlink": "body",
    "abstract_label_zh": "abstract_body",
    "abstract_label_en": "abstract_body_en",
    "keywords_content_en": "keywords_en",
    "heading_3_inline": "heading_3",
    "intro_label": "introduction",
    "corresponding_mark": "author_line",
    "doi_label": "doi_line",
    "classification_label": "classification_line",
}
SOURCE_COUNTERPARTS = {
    "Heading 1": ("一级标题",),
    "Heading 2": ("二级标题",),
    "Heading 3": ("三级标题",),
    "摘要标题": ("一级标题",),
    "Abstract 标题": ("Abstract",),
    "Abstract": ("text",),
    "关键词标签": ("关键词",),
    "Keywords 标签": ("样式2",),
    "TOC 1": ("目录 1",),
    "TOC 2": ("目录 2",),
    "TOC 3": ("目录 3",),
    "Table Caption": ("表名",),
    "Table": ("Normal Table",),
    "参考文献标题": ("一级标题",),
    "致谢标题": ("一级标题",),
}


@pytest.fixture(params=[name for name in SOURCE_FILES if (TEMPLATE.parent / name / "profile.yaml").is_file()],
                ids=lambda name: name)
def package(request):
    return TEMPLATE.parent / request.param


@pytest.fixture
def profile(package):
    return yaml.safe_load((package / "profile.yaml").read_text(encoding="utf-8"))


def _chain(style):
    layers = []
    while style is not None:
        layers.append(style.element)
        style = style.base_style
    return layers[::-1]


def _attributes(parts, path):
    values = {}
    for part in parts:
        node = part.find(path)
        if node is not None:
            values.update({etree.QName(key).localname: value for key, value in node.attrib.items()})
    return values


def _switch(parts, tag):
    for part in reversed(parts):
        node = part.find(qn(f"w:{tag}"))
        if node is not None:
            return node.get(qn("w:val"), "1") not in {"0", "false", "off"}
    return False


def _first_line(parts):
    for part in reversed(parts):
        indent = _attributes([part], qn("w:ind"))
        if "firstLineChars" in indent:
            return int(indent["firstLineChars"]) / 100
        if "hangingChars" in indent:
            return -int(indent["hangingChars"]) / 100
        if "firstLine" in indent:
            return f'{int(indent["firstLine"]) / 20:g} 磅'
    return 0


def _right_tab(parts):
    for part in reversed(parts):
        tabs = part.find(qn("w:tabs"))
        if tabs is not None:
            for tab in tabs:
                if tab.get(qn("w:val")) == "right":
                    return tab.get(qn("w:leader"), "none"), int(tab.get(qn("w:pos"))) / 20
    return None, None


def _actual_format(document, style=None, context=None):
    defaults = document.styles.element.find(qn("w:docDefaults"))
    styles = _chain(context) + _chain(style)
    paths = [
        f'{qn("w:rPrDefault")}/{qn("w:rPr")}',
        f'{qn("w:pPrDefault")}/{qn("w:pPr")}',
    ]
    run, paragraph = (
        [part for part in [defaults.find(path), *(layer.find(qn(tag)) for layer in styles)]
         if part is not None]
        for path, tag in zip(paths, ("w:rPr", "w:pPr"), strict=True)
    )
    font = _attributes(run, qn("w:rFonts"))
    size = _attributes(run, qn("w:sz")).get("val")
    color = _attributes(run, qn("w:color")).get("val", "auto")
    spacing = _attributes(paragraph, qn("w:spacing"))
    align = _attributes(paragraph, qn("w:jc")).get("val", "left")
    indent = _attributes(paragraph, qn("w:ind"))
    outline_level = int(_attributes(paragraph, qn("w:outlineLvl")).get("val", 9))
    tab_leader, tab_pt = _right_tab(paragraph)
    line_value = int(spacing.get("line", 240))
    line_rule = spacing.get("lineRule", "auto")
    return {
        "font_east_asia": font.get("eastAsia"),
        "font_latin": font.get("ascii"),
        "font_hansi": font.get("hAnsi"),
        "size_pt": int(size) / 2 if size is not None else None,
        "bold": _switch(run, "b"),
        "character_spacing_pt": int(_attributes(run, qn("w:spacing")).get("val", 0)) / 20,
        "color": "000000" if color == "auto" else color,
        "underline": _attributes(run, qn("w:u")).get("val", "none"),
        "vertical_align": _attributes(run, qn("w:vertAlign")).get("val", "baseline"),
        "alignment": "justify" if align == "both" else align,
        "first_line_chars": _first_line(paragraph),
        "left_indent_chars": int(indent["leftChars"]) / 100 if "leftChars" in indent else None,
        "left_indent_pt": int(indent.get("left", 0)) / 20,
        "right_indent_pt": int(indent.get("right", 0)) / 20,
        "space_before_pt": int(spacing.get("before", 0)) / 20,
        "space_after_pt": int(spacing.get("after", 0)) / 20,
        "line_spacing": line_value / 240 if line_rule == "auto" else f"{line_rule} {line_value / 20:g} 磅",
        "page_break_before": _switch(paragraph, "pageBreakBefore"),
        "keep_with_next": _switch(paragraph, "keepNext"),
        "keep_lines": _switch(paragraph, "keepLines"),
        "outline_level": outline_level + 1 if outline_level < 9 else None,
        "right_tab": tab_leader,
        "right_tab_pt": tab_pt,
    }


def _expected_format(profile, role, context=None):
    expected = {
        "underline": "none", "vertical_align": "baseline",
        "outline_level": None, "right_tab": None, "left_indent_chars": None,
        **profile["defaults"]["run"], **profile["defaults"]["paragraph"],
        **(context or {}), **role,
    }
    expected["font_hansi"] = expected["font_latin"]
    page = profile["page"]
    # Word 用 1/20 磅分别存储纸张宽度和两侧页边距。
    twips = [round(page[key] * 1440 / 2.54) for key in ("width_cm", "left_cm", "right_cm")]
    expected["right_tab_pt"] = (twips[0] - twips[1] - twips[2]) / 20 if expected["right_tab"] else None
    return expected


def _differences(actual, expected):
    return {key: (value, expected[key]) for key, value in actual.items() if value != expected[key]}


def _check_table(document, profile):
    table = profile["table"]
    style = document.styles[profile["roles"]["table_style"]["style"]].element
    assert style.xpath("w:tblPr/w:jc/@w:val") == [table["alignment"]]
    assert style.xpath("w:pPr/w:jc/@w:val") == [table["cell_alignment"]]
    assert style.xpath("w:tcPr/w:vAlign/@w:val") == [table["cell_vertical_alignment"]]
    assert style.xpath("w:trPr/w:cantSplit/@w:val") == [str(int(not table["allow_split"]))]
    for side in ("top", "bottom"):
        value, = style.xpath(f"w:tblPr/w:tblBorders/w:{side}/@w:sz")
        assert int(value) / 8 == table[f"{side}_border_pt"]
    for side in ("left", "right", "insideV", "insideH"):
        assert style.xpath(f"w:tblPr/w:tblBorders/w:{side}/@w:val") == ["nil"]
    value, = style.xpath('w:tblStylePr[@w:type="firstRow"]/w:tcPr/w:tcBorders/w:bottom/@w:sz')
    assert int(value) / 8 == table["header_border_pt"]


def test_reference_roles_match_profile(package, profile, tmp_path):
    copyfile(package / "profile.yaml", tmp_path / "profile.yaml")
    reference = tmp_path / "reference.docx"
    args = ["make-reference", str(tmp_path)]
    parts = []
    for _ in range(2):
        result = CliRunner().invoke(app, args)
        assert result.exit_code == 0, result.output
        with ZipFile(reference) as archive:
            parts.append({name: archive.read(name) for name in archive.namelist()})
    assert parts[0] == parts[1]
    with ZipFile(package / "reference.docx") as archive:
        assert parts[0]["word/styles.xml"] == archive.read("word/styles.xml")

    document = Document(reference)
    assert not _differences(_actual_format(document), _expected_format(profile, {}))
    types = {"paragraph": WD_STYLE_TYPE.PARAGRAPH, "character": WD_STYLE_TYPE.CHARACTER,
             "table": WD_STYLE_TYPE.TABLE}
    for key, role in profile["roles"].items():
        context_role = profile["roles"].get(INLINE_CONTEXT.get(key))
        context = document.styles[context_role["style"]] if context_role else None
        expected = _expected_format(profile, role, context_role)
        for name in (role["style"], *role.get("aliases", ())):
            style = document.styles[name]
            assert style.type == types[role.get("type", "paragraph")]
            differences = _differences(_actual_format(document, style, context), expected)
            assert not differences, f"{key} / {name}：{differences}"

    section = document.sections[0]
    for field, key in (
        ("page_width", "width_cm"), ("page_height", "height_cm"),
        ("top_margin", "top_cm"), ("bottom_margin", "bottom_cm"),
        ("left_margin", "left_cm"), ("right_margin", "right_cm"),
        ("header_distance", "header_cm"), ("footer_distance", "footer_cm"),
    ):
        assert getattr(section, field).cm == pytest.approx(profile["page"][key], abs=0.001)

    header = document.styles[profile["roles"]["header"]["style"]].element
    if expected_border := profile["roles"]["header"].get("bottom_border"):
        border, = header.xpath("w:pPr/w:pBdr/w:bottom")
        assert border.get(qn("w:val")) == expected_border["style"]
        assert border.get(qn("w:color")) == expected_border["color"]
        assert int(border.get(qn("w:space"))) == expected_border["space_pt"]
        assert int(border.get(qn("w:sz"))) / 8 == expected_border["width_pt"]
    if "columns" in profile["page"]:
        assert section._sectPr.xpath("w:cols/@w:num") == [str(profile["page"]["columns"])]
    _check_table(document, profile)

    with ZipFile(reference) as archive:
        xml = (archive.read(name) for name in archive.namelist() if name.endswith(".xml"))
        for contents in xml:
            root = etree.fromstring(contents)
            ns = {"w": etree.QName(qn("w:styles")).namespace}
            assert not root.xpath("//w:start|//w:end|//@w:start|//@w:end", namespaces=ns)
            assert not root.xpath("//w:rFonts/@*[contains(., ';')]", namespaces=ns)


def source_differences(package, profile):
    document = Document(package / "source" / SOURCE_FILES[package.name])
    school = {style.name: style for style in document.styles}
    counterparts = SOURCE_COUNTERPARTS if package == TEMPLATE else {
        "Heading 2": ("标题2",), "Heading 3": ("标题3",), "Table": ("Normal Table",),
        "学生信息": ("班级",), "原文作者信息": ("班级",),
    }
    for key, role in profile["roles"].items():
        expected = _expected_format(profile, role, profile["roles"].get(INLINE_CONTEXT.get(key)))
        for name in (role["style"], *role.get("aliases", ())):
            candidates = [source for source in (name, *counterparts.get(name, ())) if source in school]
            if not candidates:
                yield key, name, None, {}
            for source in candidates:
                style = school[source]
                context = school["Normal"] if style.type == WD_STYLE_TYPE.CHARACTER else None
                actual = _actual_format(document, style, context)
                if role.get("type") == "character" and style.type != WD_STYLE_TYPE.CHARACTER:
                    actual = {field: actual[field] for field in (
                        "font_east_asia", "font_latin", "font_hansi", "size_pt", "bold",
                        "character_spacing_pt", "color", "underline", "vertical_align",
                    )}
                yield key, name, source, _differences(actual, expected)


def test_report_school_template_style_differences(package, profile, capsys):
    readme = (package / "README.md").read_text(encoding="utf-8")
    with capsys.disabled():
        print(f"\n{package.name} 学校模板 → profile（按样式继承）")
        for _, name, source, changes in source_differences(package, profile):
            if source is None:
                print(f"{name}：无同名或对应样式")
                continue
            print(f"{source} → {name}：{changes or '核对字段相同'}")
            if changes and package != TEMPLATE:
                assert f"| `{source}` → `{name}` |" in readme
