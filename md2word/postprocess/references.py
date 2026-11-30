import re

from docx.oxml.ns import qn
from docx.text.run import Run

from .paragraphs import apply_style
from .structure import insert_heading


def apply(document, profile):
    roles = profile["roles"]
    style = roles["bibliography_entry"]["style"]
    entries = [p for p in document.paragraphs if p.style.name in ("Bibliography", style)]
    if not entries:
        return
    if not profile["bibliography"].get("numbered"):
        insert_heading(document, entries[0]._p, roles["bibliography_title"])
    for paragraph in entries:
        apply_style(paragraph, style)
        match = re.match(r"^\s*\[(\d+)]\s*", paragraph.text)
        if not match:
            raise ValueError(f"参考文献条目没有数字编号。{paragraph.text}")
        remaining = match.end()
        for node in paragraph._p.iter(qn("w:r")):
            if not remaining:
                break
            run = Run(node, paragraph)
            text = run.text
            run.text = text[remaining:]
            remaining = max(0, remaining - len(text))
        prefix = profile["bibliography"]["entry_prefix"].format(n=match[1])
        run = paragraph.add_run(prefix)
        paragraph._p.pPr.addnext(run._r)
