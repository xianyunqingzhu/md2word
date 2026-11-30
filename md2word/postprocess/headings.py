from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

from ..ooxml import remove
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
            role = roles[target["role"]]
            apply_style(paragraph, role["style"])
            if role.get("run_in"):
                _merge_next(document, paragraph, role, roles)


def _merge_next(document, heading, role, roles):
    node = heading._p.getnext()
    if node is None or node.tag != qn("w:p"):
        return
    paragraph = Paragraph(node, document._body)
    body = roles["body"]
    if paragraph.style.name not in (body["style"], *body.get("aliases", ())) or not paragraph.text.strip():
        return
    if paragraph._p.xpath("w:pPr/w:sectPr | w:pPr/w:numPr"):
        return
    for run in heading.runs:
        run.style = roles[role["run_in_role"]]["style"]
    heading.add_run(role["run_in_separator"])
    remove(node, "pPr")
    heading._p.extend(node)
    node.getparent().remove(node)
