from docx.oxml.ns import qn

from ..ooxml import remove


def apply_style(paragraph, style):
    paragraph.style = style
    props = paragraph._p.pPr
    remove(props, "spacing", "ind", "tabs", "jc", "pageBreakBefore",
           "keepLines", "keepNext", "outlineLvl")


def bookmarked_blocks(start):
    marker_id = start.get(qn("w:id"))
    for child in start.itersiblings():
        if child.tag == qn("w:bookmarkEnd") and child.get(qn("w:id")) == marker_id:
            return
        yield child
    raise ValueError(f"书签 {start.get(qn('w:name'))} 缺少结束标记。")
