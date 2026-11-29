import re

from docx.oxml.ns import qn
from docx.shared import Pt
from docx.text.run import Run


_NUMBERS = re.compile(r"\[\s*(\d+(?:\s*[-–—,，]\s*\d+)*)\s*\]")


def apply(document, profile):
    numbering = profile["numbering"]
    role = profile["roles"]["citation"]
    style = document.styles[role["style"]]

    def format_numbers(match):
        number = re.sub(r"\s*[-–—]\s*", lambda _: numbering["citation_range_separator"], match[1])
        number = re.sub(r"\s*[,，]\s*", lambda _: numbering["citation_list_separator"], number)
        return numbering["citation"].format(n=number)

    for node in document._element.body.xpath(".//w:r[w:rPr/w:rStyle]"):
        if node.rPr.rStyle.val != style.style_id:
            continue
        run = Run(node, document._body)
        text = run.text
        normalized = _NUMBERS.sub(format_numbers, text)
        if normalized != text:
            run.text = normalized
        run.font.size = Pt(role["size_pt"])
        run.font.bold = role["bold"]
        run.font.superscript = role["vertical_align"] == "superscript"
