from pathlib import Path
from zipfile import ZipFile

from lxml import etree

_WORD_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_W = f"{{{_WORD_NS}}}"
_NS = {"w": _WORD_NS}
_COMMENTS = {"comments", "commentsExtended", "commentsExtensible", "commentsIds", "people"}
_DC = "{http://purl.org/dc/elements/1.1/}"


def _remove(element: etree._Element) -> None:
    element.getparent().remove(element)


def _accept_revisions(root: etree._Element) -> None:
    # 行、单元格及段落标记上的修订作用于对应的结构。
    for element in root.xpath(".//w:tr[w:trPr/w:del] | .//w:tc[w:tcPr/w:cellDel]", namespaces=_NS):
        _remove(element)
    for paragraph in reversed(root.xpath(".//w:p[w:pPr/w:rPr/w:del]", namespaces=_NS)):
        following = paragraph.getnext()
        if following is not None and following.tag == _W + "p":
            offset = int(following.find(_W + "pPr") is not None)
            for child in list(paragraph):
                if child.tag != _W + "pPr":
                    following.insert(offset, child)
                    offset += 1
            _remove(paragraph)

    etree.strip_elements(
        root,
        *(
            _W + name
            for name in (
                "del", "moveFrom", "moveFromRangeStart", "moveFromRangeEnd", "moveToRangeStart",
                "moveToRangeEnd", "rPrChange", "pPrChange", "sectPrChange", "tblPrChange",
                "tblGridChange", "trPrChange", "tcPrChange", "numberingChange", "cellIns",
                "cellDel", "cellMerge", "trackRevisions", "commentReference", "commentRangeStart",
                "commentRangeEnd", "annotationRef",
            )
        ),
    )
    etree.strip_tags(root, _W + "ins", _W + "moveTo")


def accepted_docx(source: Path, destination: Path) -> dict[str, str]:
    """生成接受修订的临时副本，并返回原文件属性中的题名和作者。"""
    parser = etree.XMLParser(resolve_entities=False, no_network=True)
    properties = {}
    with ZipFile(source) as original, ZipFile(destination, "w") as cleaned:
        if "word/document.xml" not in original.namelist():
            raise ValueError("文件中找不到 Word 正文。")
        removed = {
            name
            for name in original.namelist()
            if name.startswith("word/") and Path(name).name.split(".", 1)[0] in _COMMENTS
        }
        for member in original.infolist():
            name = member.filename
            if name in removed:
                continue
            data = original.read(member)
            if name == "docProps/core.xml":
                core = etree.fromstring(data, parser)
                properties = {
                    "title": core.findtext(_DC + "title", "").strip(),
                    "author": core.findtext(_DC + "creator", "").strip(),
                }
            if name.startswith("word/") and name.endswith(".xml"):
                root = etree.fromstring(data, parser)
                _accept_revisions(root)
            elif name == "[Content_Types].xml":
                root = etree.fromstring(data, parser)
                for item in list(root):
                    if item.get("PartName", "").lstrip("/") in removed:
                        _remove(item)
            elif name.endswith(".rels"):
                root = etree.fromstring(data, parser)
                for item in list(root):
                    if item.get("Type", "").rsplit("/", 1)[-1] in _COMMENTS:
                        _remove(item)
            else:
                cleaned.writestr(member, data)
                continue
            cleaned.writestr(member, etree.tostring(root, encoding="UTF-8", xml_declaration=True))
    return properties
