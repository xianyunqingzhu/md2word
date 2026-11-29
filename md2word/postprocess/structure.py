from copy import deepcopy

from docx.enum.section import WD_SECTION_START
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

from ..ooxml import add, element, remove
from .paragraphs import bookmarked_blocks


def _take_division(body, bookmarks, name):
    start = bookmarks.get(f"md2word_{name}")
    if start is None:
        return []
    contents = list(bookmarked_blocks(start))
    end = (contents[-1] if contents else start).getnext()
    for node in (start, *contents, end):
        body.remove(node)
    return contents


def _field(paragraph, instruction):
    for kind in ("begin", "instruction", "separate", "end"):
        run = add(paragraph, "r")
        if kind == "instruction":
            code = add(run, "instrText")
            code.set(qn("xml:space"), "preserve")
            code.text = f" {instruction} "
        else:
            attributes = {"fldCharType": kind}
            if kind == "begin":
                attributes["dirty"] = "true"
            add(run, "fldChar", **attributes)


def insert_heading(document, before, role):
    node = element("p")
    before.addprevious(node)
    paragraph = Paragraph(node, document._body)
    paragraph.style = role["style"]
    paragraph.add_run(role["text"])
    return node


def _keywords(document, blocks, roles, language):
    for i, node in enumerate(block for block in blocks if block.tag == qn("w:p")):
        paragraph = Paragraph(node, document._body)
        paragraph.style = roles["keywords"]["style"]
        for run in paragraph.runs:
            run.style = roles["keywords_content"]["style"]
        if i == 0:
            label = roles[f"keywords_label_{language}"]
            run = paragraph.add_run(label["text"], style=label["style"])
            # Word 会给只含西文的字符样式回填段落的东亚字体，显式保留标签的字形设置。
            if "font_east_asia" in label:
                run._r.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), label["font_east_asia"])
            node.insert(1, run._r)
            if label["content_separator"]:
                separator = paragraph.add_run(label["content_separator"])
                run._r.addnext(separator._r)


def _headers_and_page_numbers(section, rule, metadata, roles):
    section.start_type = WD_SECTION_START.NEW_PAGE if rule["new_page"] else WD_SECTION_START.CONTINUOUS
    section.different_first_page_header_footer = False

    numbering = {"fmt": rule["page_format"]}
    if rule["page_start"] is not None:
        numbering["start"] = rule["page_start"]
    section._sectPr.insert_element_before(element("pgNumType", **numbering), "w:cols", "w:docGrid")

    header = section.header
    footer = section.footer
    header.is_linked_to_previous = False
    footer.is_linked_to_previous = False
    title = rule["header_left"]
    if title.startswith("meta."):
        title = metadata[title.removeprefix("meta.")]
    top = header.paragraphs[0]
    top.style = roles["header"]["style"]
    top.add_run(title)
    bottom = footer.paragraphs[0]
    bottom.style = roles["footer"]["style"]
    if rule["page_location"] == "header_right":
        top.add_run("\t")
        _field(top._p, "PAGE")
    if rule["page_location"] == "footer_center":
        _field(bottom._p, "PAGE")


def apply(document, metadata, profile, bookmarks):
    roles = profile["roles"]
    body = document._element.body
    divisions = {
        name: _take_division(body, bookmarks, name)
        for name in ("abstract", "keywords", "abstract_en", "keywords_en")
    }
    body_start = body[0]
    if body_start.tag == qn("w:sectPr"):
        raise ValueError("文稿缺少正文。")
    _keywords(document, divisions["keywords"], roles, "zh")
    _keywords(document, divisions["keywords_en"], roles, "en")
    front_blocks = {
        "abstract_zh": divisions["abstract"] + divisions["keywords"],
        "abstract_en": divisions["abstract_en"] + divisions["keywords_en"],
    }

    # 每个分节符存储它前一节的页面设置。
    final_section = body.sectPr
    remove(final_section, "pgNumType", "headerReference", "footerReference")
    document.settings.odd_and_even_pages_header_footer = False
    section_rules = [rule for rule in profile["sections"] if rule["new_section"]]
    for i, rule in enumerate(section_rules):
        name = rule["id"]
        anchor = body_start
        if title_role := rule.get("title_role"):
            anchor = insert_heading(document, body_start, roles[title_role])
        if name == "toc":
            levels = profile["toc"]["outline_levels"]
            toc = element("p")
            body_start.addprevious(toc)
            _field(toc, f'TOC \\o "{min(levels)}-{max(levels)}" \\h \\z \\u')
        for block in front_blocks.get(name, ()):
            body_start.addprevious(block)
        if i:
            separator = element("p")
            separator.get_or_add_pPr().append(deepcopy(final_section))
            anchor.addprevious(separator)
    for section, rule in zip(document.sections, section_rules, strict=True):
        _headers_and_page_numbers(section, rule, metadata, roles)
