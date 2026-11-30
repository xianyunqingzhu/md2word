from collections import defaultdict
from copy import deepcopy

from docx.enum.section import WD_SECTION_START
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

from ..ooxml import add, element, remove
from ..templates import DIVISIONS, division_role, matter_blocks, section_rules
from .paragraphs import bookmarked_blocks


def _take_division(body, start):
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


def insert_heading(document, before, role, text=None):
    node = element("p")
    before.addprevious(node)
    paragraph = Paragraph(node, document._body)
    paragraph.style = role["style"]
    paragraph.add_run(role["text"] if text is None else text)
    return node


def _add_label(paragraph, label):
    node = paragraph._p
    run = paragraph.add_run(label["text"], style=label["style"])
    # Word 会给只含西文的字符样式回填段落的东亚字体。
    if "font_east_asia" in label:
        run._r.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), label["font_east_asia"])
    node.insert(1, run._r)
    if separator := label.get("content_separator"):
        run._r.addnext(paragraph.add_run(separator)._r)


def _keywords(document, blocks, roles, language, paragraph_role):
    for i, node in enumerate(block for block in blocks if block.tag == qn("w:p")):
        paragraph = Paragraph(node, document._body)
        paragraph.style = roles[paragraph_role]["style"]
        for run in paragraph.runs:
            run.style = roles.get(f"keywords_content_{language}", roles["keywords_content"])["style"]
        if i == 0:
            _add_label(paragraph, roles[f"keywords_label_{language}"])


def header_text(rule, metadata):
    title = rule["header_left"]
    if title.startswith("meta."):
        title = metadata.get(title.removeprefix("meta.")) or ""
    return " ".join(title.splitlines()) + rule.get("header_suffix", "")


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
    top = header.paragraphs[0]
    top.style = roles["header"]["style"]
    top.add_run(header_text(rule, metadata))
    bottom = footer.paragraphs[0]
    bottom.style = roles["footer"]["style"]
    if rule["page_location"] == "header_right":
        top.add_run("\t")
        _field(top._p, "PAGE")
    if rule["page_location"] == "footer_center":
        _field(bottom._p, "PAGE")


def _target_paragraph(targets, bookmarks, role):
    for target in targets:
        if target["role"] == role:
            return bookmarks[target["marker"]].getparent()
    return None


def meta_lines(block, metadata):
    values = defaultdict(str, {key: "" if value is None else value for key, value in metadata.items()})
    segments = block.get("runs", [block])
    return [(segment.get("text", "{" + block["id"] + "}").format_map(values), segment.get("inline_role"))
            for segment in segments]


def _meta_paragraph(document, end, block, metadata, roles):
    node = element("p")
    end.addprevious(node)
    paragraph = Paragraph(node, document._body)
    paragraph.style = roles[block["role"]]["style"]
    for text, role in meta_lines(block, metadata):
        style = roles[role]["style"] if role else None
        if marker := block.get("superscript_marker"):
            for i, piece in enumerate(text.split(marker)):
                if i:
                    paragraph.add_run(marker, style=roles[block["marker_role"]]["style"])
                if piece:
                    paragraph.add_run(piece, style=style)
        else:
            paragraph.add_run(text, style=style)


def apply(document, metadata, profile, bookmarks, targets, parts, sources):
    roles = profile["roles"]
    body = document._element.body
    divisions = {
        name: _take_division(body, bookmarks.get(f"md2word_{division.replace('-', '_')}"))
        for name, division in DIVISIONS.items()
    }
    blocks = list(matter_blocks(profile))
    ids = {block["id"] for block in blocks}
    for language in ("zh", "en"):
        name = f"keywords_{language}"
        _keywords(document, divisions[name], roles, language, division_role(profile, name))
        if name not in ids:
            divisions[f"abstract_{language}"] += divisions[name]

    refs = next((node for node in body if (node.get(qn("w:name")) or "").lstrip("_") == "refs"), None)
    bibliography = _take_division(body, refs)
    if (heading := _target_paragraph(targets, bookmarks, "bibliography_title")) is not None:
        body.remove(heading)
        bibliography.insert(0, heading)
    end = body.sectPr
    acknowledgments = []
    if (heading := _target_paragraph(targets, bookmarks, "acknowledgments_title")) is not None:
        acknowledgments = [heading, *(node for node in heading.itersiblings() if node is not end)]
        for node in acknowledgments:
            body.remove(node)
    translations = [_take_division(body, bookmarks.get(f"md2word_part_{i}")) for i in range(1, len(parts) + 1)]
    chapters = [node for node in body if node is not end]
    if not (chapters or translations):
        raise ValueError("文稿缺少正文。")
    for node in chapters:
        body.remove(node)
    contents = {**divisions, "body": chapters, "bibliography": bibliography, "acknowledgments": acknowledgments}

    remove(end, "pgNumType", "headerReference", "footerReference")
    document.settings.odd_and_even_pages_header_footer = False

    section_started = False

    def start_section():
        nonlocal section_started
        if section_started:
            separator = element("p")
            # 分节符存储前一节的页面设置。
            separator.get_or_add_pPr().append(deepcopy(end))
            end.addprevious(separator)
        section_started = True

    for block in blocks:
        name = block["id"]
        if name == "body" and parts:
            settings = profile["subdocuments"]
            for part, nodes in zip(parts, translations, strict=True):
                start_section()
                insert_heading(document, end, roles[settings["title_role"]], part.title)
                if author := part.value("author-info"):
                    insert_heading(document, end, roles[settings["author_role"]], author)
                for node in nodes:
                    end.addprevious(node)
                source_role = roles[settings["source_role"]]
                insert_heading(document, end, source_role, source_role["text"] + sources.get(part.value("source"), ""))
            continue
        if block.get("new_section"):
            start_section()
        if name in contents:
            nodes = contents[name]
            if name.startswith("abstract_"):
                if title_role := block.get("title_role"):
                    insert_heading(document, end, roles[title_role])
                if nodes and (label := block.get("label_role")):
                    _add_label(Paragraph(nodes[0], document._body), roles[label])
            for node in nodes:
                end.addprevious(node)
        elif name == "toc":
            insert_heading(document, end, roles[block.get("title_role", "toc_title")])
            levels = profile["toc"]["outline_levels"]
            toc = element("p")
            end.addprevious(toc)
            _field(toc, f'TOC \\o "{min(levels)}-{max(levels)}" \\h \\z \\u')
        else:
            _meta_paragraph(document, end, block, metadata, roles)
    for section, rule in zip(document.sections, section_rules(profile, len(parts)), strict=True):
        values = {**metadata, "title": parts[rule["part"]].title} if "part" in rule else metadata
        _headers_and_page_numbers(section, rule, values, roles)
