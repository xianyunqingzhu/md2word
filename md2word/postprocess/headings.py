from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

from .paragraphs import apply_style, bookmarked_blocks


def apply(document, roles, targets, bookmarks):
    for target in targets:
        if target["type"] == "heading" and target["role"]:
            marker = bookmarks[target["marker"]]
            node = marker.getparent()
            if node.tag != qn("w:p"):
                node = next((block for block in bookmarked_blocks(marker) if block.tag == qn("w:p")), None)
                if node is None:
                    raise ValueError(f"找不到标题 {target['label']} 对应的段落。")
            paragraph = Paragraph(node, document._body)
            apply_style(paragraph, roles[target["role"]]["style"])
