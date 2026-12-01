import re
from io import BytesIO
from math import ceil

from docx.oxml.ns import qn
from lxml import etree
from PIL import Image

from ..postprocess.images import FIGURE_DESCRIPTION_PREFIX
from .formatting import _attributes, _on, _value
from .lint import ENGLISH_CAPTION_FIX


def _tag(node):
    return etree.QName(node).localname


def _borders(layers, group):
    result = {}
    for layer in layers:
        if layer is not None and (borders := layer.find(qn(f"w:{group}"))) is not None:
            for border in borders:
                name = {"start": "left", "end": "right"}.get(_tag(border), _tag(border))
                result[name] = (border.get(qn("w:val")), int(border.get(qn("w:sz"), 0)) / 8)
    return result


def _present(border):
    return border is not None and border[0] not in ("none", "nil")


def _format_border(border):
    return f"{border[0]} {border[1]:g} 磅" if _present(border) else "无"


def tables(manuscript):
    expectations = manuscript.profile["table"]
    check = manuscript.report.check
    for index, table in enumerate(manuscript.document.tables, 1):
        where = f"第 {index} 张表格"
        direct = table._tbl.tblPr
        chain = manuscript.format._chain(_value(direct, "tblStyle"))
        layers = [*manuscript.format._parts(chain, "tblPr"), direct]
        alignment = next((value for layer in reversed(layers) if (value := _value(layer, "jc"))), "left")
        check(where, "表格对齐", alignment, expectations["alignment"])
        border = _borders(layers, "tblBorders")
        for side, label in (("top", "顶线"), ("bottom", "底线")):
            check(where, f"{label}（磅）", _format_border(border.get(side)),
                  _format_border(("single", expectations[f"{side}_border_pt"])))
        vertical = ("left", "right", "insideV") if not expectations["vertical_borders"] else ()
        for side in (*vertical, "insideH"):
            check(where, f"表格边框 {side}", _format_border(border.get(side)), "无")

        first_row = [condition for style in chain for condition in style.findall(qn("w:tblStylePr"))
                     if condition.get(qn("w:type")) == "firstRow"]
        uses_first_row = _on(_attributes(direct, "tblLook").get("firstRow", "0"))
        for i, row in enumerate(table.rows, 1):
            condition = first_row if i == 1 and uses_first_row else []
            row_layers = [*manuscript.format._parts((*chain, *condition), "trPr"), row._tr.trPr]
            flags = [_on(_value(layer, "cantSplit", "1")) for layer in row_layers
                     if layer is not None and layer.find(qn("w:cantSplit")) is not None]
            check(f"{where}第 {i} 行", "禁止行跨页", flags[-1] if flags else False, not expectations["allow_split"])
            for j, cell in enumerate(row._tr.tc_lst, 1):
                cell_where = f"{where}第 {i} 行第 {j} 格"
                cell_layers = [*manuscript.format._parts((*chain, *condition), "tcPr"), cell.tcPr]
                rules = _borders(cell_layers, "tcBorders")
                for side in vertical:
                    check(cell_where, f"单元格边框 {side}", _format_border(rules.get(side)), "无")
                if i == 1:
                    check(cell_where, "表头下线", _format_border(rules.get("bottom")),
                          _format_border(("single", expectations["header_border_pt"])))
                align = next((value for layer in reversed(cell_layers) if layer is not None
                              and (value := _value(layer, "vAlign"))), "top")
                check(cell_where, "垂直对齐", align, expectations["cell_vertical_alignment"])


def _bookmarked_text(body):
    names, active, text = {}, {}, {}
    for node in body.iter(qn("w:bookmarkStart"), qn("w:bookmarkEnd"), qn("w:t")):
        if node.tag == qn("w:bookmarkStart"):
            bookmark_id = node.get(qn("w:id"))
            name = node.get(qn("w:name"))
            active[bookmark_id] = name
            text[name] = []
            names[name] = node
        elif node.tag == qn("w:bookmarkEnd"):
            active.pop(node.get(qn("w:id")), None)
        else:
            for name in active.values():
                text[name].append(node.text or "")
    return names, {name: "".join(parts).strip() for name, parts in text.items()}


def _numbers_in_order(manuscript, bib_count):
    profile = manuscript.profile["numbering"]
    prefix, suffix = profile["citation"].split("{n}", 1)
    delimiter = (profile["citation_range_separator"], profile["citation_list_separator"])
    separator = "|".join(re.escape(value) for value in delimiter)
    pattern = re.compile(re.escape(prefix) + rf"(\d+(?:(?:{separator})\d+)*)" + re.escape(suffix))
    cited = {}
    for info in manuscript.paragraphs:
        text, groups = "", []
        for run in info.paragraph._p.iter(qn("w:r")):
            value = "".join(run.xpath("w:t/text()"))
            if not value:
                continue
            style = manuscript.format.run_style(run) or ""
            if manuscript.style_roles.get(style.casefold()) == "citation":
                text += value
            elif text:
                groups.append(text)
                text = ""
        groups.append(text)
        for group in groups:
            for match in pattern.finditer(group):
                for token in match[1].split(delimiter[1]):
                    bounds = [int(value) for value in token.split(delimiter[0])]
                    if len(bounds) == 2 and 0 < bounds[0] <= bounds[1] <= bib_count:
                        cited.update(dict.fromkeys(range(bounds[0], bounds[1] + 1)))
                    else:
                        cited.update(dict.fromkeys(bounds))
    return list(cited)


def numbering(manuscript, manifest):
    numbers = manuscript.profile["numbering"]
    separator = numbers["label_separator"]
    by_chapter = numbers.get("scope", "chapter") == "chapter"
    primary = {"heading_1"}
    if manuscript.profile["bibliography"].get("numbered"):
        primary.add("bibliography_title")
    chapter_number = re.escape(numbers["heading"][0]).replace(r"\{chapter\}", r"\d+")
    counts = {"figure": 0, "table": 0, "equation": 0}
    bib, chapter, chapters, section = [], 0, 0, 1
    total = dict.fromkeys(counts, 0)
    check = manuscript.report.check
    prefix = manuscript.profile["bibliography"]["entry_prefix"]
    entry_pattern = re.compile("^" + re.escape(prefix).replace(re.escape("{n}"), r"(\d+)"))
    bilingual = manuscript.profile.get("caption", {}).get("bilingual")
    captions = {(entry["type"], entry["number"]): entry for entry in manuscript.targets.values()
                if "caption_en" in entry}
    for index, info in enumerate(manuscript.paragraphs):
        role, text = info.role, info.text
        if manuscript.profile.get("subdocuments") and info.section != section:
            section, chapter = info.section, 0
            if by_chapter:
                counts = dict.fromkeys(counts, 0)
        if role in primary and re.fullmatch(chapter_number, text.split(separator, 1)[0]):
            chapter += 1
            chapters += 1
            if by_chapter:
                counts = dict.fromkeys(counts, 0)
        if role == "bibliography_entry":
            match = entry_pattern.match(text)
            bib.append(int(match[1]) if match else None)
            check(info.where, "参考文献编号和编号后空格", text[:match.end()] if match else text[:12],
                  prefix.format(n=len(bib)))
        kind = {"figure_caption": "figure", "table_caption": "table", "equation": "equation"}.get(role)
        if kind:
            total[kind] += 1
            if kind == "equation" and not text:
                continue
            counts[kind] += 1
            expected = numbers[kind].format(chapter=chapter, n=counts[kind])
            actual = text if kind == "equation" else text.split(separator, 1)[0]
            check(info.where, "按章连续编号" if by_chapter else "全文连续编号", actual, expected)
            if bilingual and kind in ("figure", "table"):
                target = captions.get((kind, actual))
                following = manuscript.paragraphs[index + 1:index + 2]
                english = following[0] if following and following[0].role == role + "_en" else None
                if target and target["caption_en"] is not None:
                    check(info.where, "中文下一行为英文题注", english.text if english else None, target["caption_en"])
                if english:
                    number = manuscript.profile["caption"][f"{kind}_en"].format(chapter=chapter, n=counts[kind])
                    check(english.where, "英文题注编号", english.text.startswith(number + separator), True)
                elif not manifest:
                    manuscript.report.add_content(None, "缺少英文题注", actual, ENGLISH_CAPTION_FIX, context=info.where)
    check("参考文献", "首次引用顺序", _numbers_in_order(manuscript, len(bib)), bib)
    manuscript.report.statistics.update({
        "章节数": chapters, "图片数": len(manuscript.document.inline_shapes),
        "表格数": len(manuscript.document.tables), "公式数": total["equation"], "参考文献数": len(bib),
    })
    if manifest is None:
        manuscript.report.unverified.append("缺少 crossref.json，交叉引用的原始标签和目标未核对。")
        return
    starts, texts = _bookmarked_text(manuscript.document._element.body)
    labels = manifest["labels"]
    for label, entry in labels.items():
        bookmark = entry["bookmark"]
        if check(f"书签 {label}", "目标书签存在", bookmark in starts, True) and entry["number"] is not None:
            value = texts[bookmark]
            actual = value if entry["type"] == "equation" else value.split(separator, 1)[0]
            check(f"书签 {label}", "目标编号", actual, entry["number"])
    for reference in manifest.get("references", ()):
        label = reference["label"]
        bookmark = reference["bookmark"]
        entry = labels[label]
        pattern = numbers.get(f"{entry['type']}_reference", "{number}")
        check(f"引用 {label}（{bookmark}）", "交叉引用编号", texts.get(bookmark, "书签缺失"),
              pattern.format(number=entry["number"], chapter=entry["chapter"]))
    if "references" not in manifest:
        manuscript.report.unverified.append("交叉引用文件未记录正文引用位置，无法逐处验证。")


def image_dpi(manuscript):
    document = manuscript.document
    threshold = manuscript.profile["figure"]["min_dpi"]
    if threshold is None:
        return
    for i, inline in enumerate(document._element.body.xpath(".//wp:inline[a:graphic//pic:pic]"), 1):
        path = inline.xpath(".//a:blip/@r:embed")
        if not path:
            manuscript.report.unverified.append(f"第 {i} 张图片未嵌入，无法计算 DPI。")
            continue
        # DPI 只需要像素尺寸。旧照片的 EXIF 字符串未必能按 UTF-8 解码。
        with Image.open(BytesIO(document.part.related_parts[path[0]].blob)) as image:
            px_width, px_height = image.size
        width, height = inline.extent.cx.inches, inline.extent.cy.inches
        dpi = min(px_width / width, px_height / height) if width and height else 0
        if dpi < threshold:
            properties = inline.find(qn("wp:docPr"))
            positions = ()
            if properties is not None:
                description = properties.get("descr", "")
                label = description.removeprefix(FIGURE_DESCRIPTION_PREFIX)
                positions = manuscript.locations.labels.get(label, ())
                if len(positions) != 1:
                    positions = manuscript.locations.images.get(properties.get("title") or description, ())
            position = positions[0] if len(positions) == 1 else None
            fix = (f"把图链接换成同一张至少 {ceil(width * threshold)} × {ceil(height * threshold)} 像素的原图，保留标签。"
                   if width and height else "把图链接换成同一张有正常像素尺寸的原图，保留标签。")
            manuscript.report.add_content(position, "图片 DPI 偏低", f"{dpi:.1f}，要求至少 {threshold}", fix,
                                            context=f"第 {i} 张图片")
        else:
            manuscript.report.passed += 1
