from hashlib import sha1

from docx.oxml.ns import qn


def apply(document, targets, bookmarks, references):
    body = document._element.body
    labels = {}
    renames = {}
    for target in targets:
        label = target["label"]
        if not label or label in labels:
            continue
        name = label if len(label) <= 40 else f"{label[:23]}_{sha1(label.encode()).hexdigest()[:16]}"
        start = bookmarks[target["marker"]]
        renames[start.get(qn("w:name"))] = name
        start.set(qn("w:name"), name)
        labels[label] = {
            "number": target["number"] or None, "type": target["type"],
            "chapter": int(target["chapter"]), "bookmark": name,
        }
        if target["role"]:
            labels[label]["role"] = target["role"]
        if "caption_number_en" in target:
            labels[label]["caption_en"] = target.get("caption_en")

    keep = set(renames.values())
    for reference in references:
        marker = reference.pop("marker")
        start = bookmarks[marker]
        name = "_" + marker
        start.set(qn("w:name"), name)
        reference["bookmark"] = name
        keep.add(name)
    for link in body.xpath(".//w:hyperlink[@w:anchor]"):
        anchor = link.get(qn("w:anchor"))
        anchor = renames.get(anchor, anchor)
        link.set(qn("w:anchor"), anchor)
        keep.add(anchor)
    ends = {end.get(qn("w:id")): end for end in body.xpath(".//w:bookmarkEnd")}
    for start in body.xpath(".//w:bookmarkStart"):
        if start.get(qn("w:name")) not in keep:
            if (end := ends.get(start.get(qn("w:id")))) is not None:
                end.getparent().remove(end)
            start.getparent().remove(start)
    for paragraph in document.paragraphs:
        if not paragraph.text.strip() and not paragraph._p.xpath(
            ".//w:sectPr | .//w:fldChar | .//w:fldSimple | .//w:drawing | .//m:oMath |"
            " .//w:br | .//w:bookmarkStart | .//w:bookmarkEnd | .//w:footnoteReference | .//w:sym"
        ):
            body.remove(paragraph._p)
    return labels
