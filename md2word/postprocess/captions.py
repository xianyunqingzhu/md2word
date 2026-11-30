from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

from .paragraphs import apply_style, bookmarked_blocks
from .structure import insert_heading


def apply(document, profile, targets, bookmarks):
    roles = profile["roles"]
    for paragraph in document.paragraphs:
        if paragraph.style.name in (roles["figure"]["style"], *roles["figure"].get("aliases", ())):
            apply_style(paragraph, roles["figure"]["style"])
    for target in targets:
        kind = target["type"]
        if kind not in ("figure", "table"):
            continue
        role = roles[f"{kind}_caption"]
        blocks = list(bookmarked_blocks(bookmarks[target["marker"]]))
        writer_style = "Image Caption" if kind == "figure" else "Table Caption"
        paragraphs = (Paragraph(block, document._body) for block in blocks if block.tag == qn("w:p"))
        caption = next((p for p in paragraphs if p.style.name in (writer_style, role["style"])), None)
        if caption is None:
            raise ValueError(f"找不到 {target['number']} 的题注。")
        apply_style(caption, role["style"])
        if kind == "table":
            objects = [block for block in blocks if block.tag == qn("w:tbl")]
        else:
            objects = [block for block in blocks if block.xpath(".//w:drawing")]
        if not objects:
            raise ValueError(f"找不到 {target['number']} 对应的图表。")
        above = profile[kind]["caption_position"] == "above"
        if above:
            objects[0].addprevious(caption._p)
        else:
            objects[-1].addnext(caption._p)
        english = target.get("caption_en")
        caption.paragraph_format.keep_with_next = above or bool(english)
        if english:
            english_node = insert_heading(document, caption._p.getnext(), roles[f"{kind}_caption_en"], english)
            Paragraph(english_node, document._body).paragraph_format.keep_with_next = above
