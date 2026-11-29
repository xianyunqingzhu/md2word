from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.shared import Pt

from ..ooxml import element, remove
from .paragraphs import apply_style, bookmarked_blocks


def number_space_pt(number, size):
    units = sum(0.5 if char.isascii() else 1 for char in number) + 1
    return units * size


def _size_math(math, points):
    for run in math.iter(qn("m:r")):
        props = run.find(qn("w:rPr"))
        if props is None:
            props = element("rPr")
            run.insert(1 if run.find(qn("m:rPr")) is not None else 0, props)
        remove(props, "sz", "szCs")
        for tag in ("sz", "szCs"):
            props.insert_element_before(element(tag, val=round(points * 2)), "w:highlight", "w:u",
                                        "w:effect", "w:bdr", "w:shd", "w:vertAlign", "w:lang")


def apply(document, roles, targets, bookmarks):
    numbers = {}
    for target in targets:
        if target["type"] == "equation":
            blocks = list(bookmarked_blocks(bookmarks[target["marker"]]))
            node = next((block for block in blocks if block.find(qn("m:oMathPara")) is not None), None)
            if node is None:
                raise ValueError(f"公式 {target['label']} 没有生成原生 Word 公式。")
            numbers[node] = target["number"]

    role = roles["equation"]
    number_role = roles["equation_number"]
    for paragraph in document.paragraphs:
        node = paragraph._p
        display = node.find(qn("m:oMathPara"))
        if display is None:
            continue
        apply_style(paragraph, role["style"])
        for math in display.findall(qn("m:oMath")):
            _size_math(math, role["size_pt"])
        if node in numbers:
            number = numbers[node]
            # 给编号和间隔预留空间，长公式就会在到达右对齐制表位前换行。
            paragraph.paragraph_format.right_indent = Pt(
                role["right_indent_pt"] + number_space_pt(number, number_role["size_pt"]),
            )
            for math in display.findall(qn("m:oMath")):
                display.addprevious(math)
            node.remove(display)
            paragraph.add_run("\t")
            run = paragraph.add_run(number, style=number_role["style"])
            run.font.size = Pt(number_role["size_pt"])
        else:
            # Word 的独占公式默认居中，另设 OMML 对齐后才会跟随段落左缩进。
            properties = display.find(qn("m:oMathParaPr"))
            if properties is None:
                properties = OxmlElement("m:oMathParaPr")
                display.insert(0, properties)
            alignment = properties.find(qn("m:jc"))
            if alignment is None:
                alignment = OxmlElement("m:jc")
                properties.append(alignment)
            alignment.set(qn("m:val"), role["alignment"])
