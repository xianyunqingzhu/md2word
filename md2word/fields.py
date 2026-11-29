from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

from docx.oxml.ns import qn
from lxml import etree


def fields(root):
    """按文档顺序读取简单域和可跨段的复杂域指令。"""
    stack = []
    for node in root.iter(qn("w:fldSimple"), qn("w:fldChar"), qn("w:instrText")):
        if node.tag == qn("w:fldSimple"):
            yield node, node.get(qn("w:instr"), "").strip()
        elif node.tag == qn("w:instrText"):
            if stack and stack[-1][1] is not None:
                stack[-1][1].append(node.text or "")
        else:
            kind = node.get(qn("w:fldCharType"))
            if kind == "begin":
                stack.append([node, []])
            elif stack and kind in ("separate", "end"):
                start, parts = stack[-1]
                if parts is not None:
                    yield start, "".join(parts).strip()
                    stack[-1][1] = None
                if kind == "end":
                    stack.pop()


def clear_update_flags(path: Path):
    """保留 Word 缓存的域结果，只清除打开时请求更新的标志。"""
    with TemporaryDirectory(prefix="md2word-fields-", dir=path.parent) as temporary:
        staged = Path(temporary) / path.name
        with ZipFile(path) as source, ZipFile(staged, "w") as output:
            for info in source.infolist():
                data = source.read(info)
                name = info.filename
                if name.endswith(".xml") and name.startswith(("word/document", "word/header", "word/footer", "word/settings")):
                    root = etree.fromstring(data)
                    for node, code in fields(root):
                        if code.split(maxsplit=1)[:1] in (["TOC"], ["PAGE"]):
                            node.attrib.pop(qn("w:dirty"), None)
                    for node in root.findall(qn("w:updateFields")):
                        root.remove(node)
                    data = etree.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)
                output.writestr(info, data)
        staged.replace(path)
