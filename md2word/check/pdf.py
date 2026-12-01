import re
import unicodedata
from collections import defaultdict, deque

import pymupdf
from docx.oxml.ns import qn

from ..timing import step


def _compact(text):
    return "".join(unicodedata.normalize("NFKC", text).split())


def _roman(value):
    text = ""
    for number, symbol in (
        (1000, "M"), (900, "CM"), (500, "D"), (400, "CD"), (100, "C"), (90, "XC"), (50, "L"),
        (40, "XL"), (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I"),
    ):
        times, value = divmod(value, number)
        text += symbol * times
    return text


def _number(page, area, top, bottom):
    height, width = page.rect.height, page.rect.width
    if area == "footer_center":
        clip = pymupdf.Rect(width * 0.25, bottom, width * 0.75, height)
        pattern = r"[IVXLCDMivxlcdm]+|\d+"
        return next((word[4] for word in page.get_text("words", clip=clip) if re.fullmatch(pattern, word[4])), "")
    clip = pymupdf.Rect(width * 0.55, 0, width, top)
    words = [word for word in page.get_text("words", clip=clip) if re.fullmatch(r"\d+", word[4])]
    return max(words, key=lambda word: word[2])[4] if words else ""


def _look_for(pages, marker, start=(0, 0)):
    for index in range(start[0], len(pages)):
        position = pages[index].find(marker, start[1] if index == start[0] else 0)
        if position >= 0:
            return index, position
    return None


def _heading_pages(pdf, manuscript, body, clips):
    outlines = defaultdict(deque)
    for level, text, page in pdf.get_toc():
        if page > 0:
            outlines[(level, _compact(text))].append(page - 1)
    locations = {}
    cursor = (0, 0)
    lines = [[_compact(line) for line in page.get_text(clip=clip, sort=True).splitlines()]
             for page, clip in zip(pdf, clips, strict=True)]
    for info in manuscript.body_headings:
        level = manuscript.roles[info.role]["outline_level"]
        text = _compact(info.text)
        candidates = outlines[(level, text)]
        if candidates:
            page = candidates.popleft()
            at = _look_for(body[page:page + 1], text)
            destination = (page, at[1]) if at else None
        else:
            # 无 PDF 大纲时仅匹配独立标题行，避开目录里带点引导线的同名条目。
            destination = next(((page, 0) for page in range(cursor[0], len(lines)) if text in lines[page]), None)
        if destination is not None:
            locations[info.paragraph._p] = destination[0]
            cursor = destination[0], destination[1] + len(text)
    return locations


def _section_pages(manuscript, body, headings):
    starts = []
    rules = manuscript.section_rules()
    for index, rule in enumerate(rules, 1):
        first = next((info for info in manuscript.paragraphs if info.section == index and not info.role in
                      {"toc_1", "toc_2", "toc_3"}), None)
        if first is None:
            starts.append((None, rule))
            continue
        page = headings.get(first.paragraph._p)
        if page is None and first.text:
            title = _compact(first.text)
            start = (starts[-1][0] + 1) if starts and starts[-1][0] is not None else 0
            page = next((i for i in range(start, len(body)) if body[i].startswith(title)), None)
        starts.append((page, rule))
    return starts


def _page_numbers(pdf, manuscript, clips, sections):
    report = manuscript.report
    labels = {}
    number = 0
    for i, (start, rule) in enumerate(sections):
        if start is None:
            report.check("PDF", f"{rule['id']} 节的起始页", "没有定位到", "定位到节首标题")
            continue
        following = sections[i + 1][0] if i + 1 < len(sections) else len(pdf)
        if following is None:
            continue
        report.check("PDF", f"{rule['id']} 节的分页顺序", following > start, True)
        if rule.get("single_page"):
            report.check("PDF", f"{rule['id']} 节的页数", following - start, 1)
        if rule["page_location"] == "none":
            continue
        if rule["page_start"] is not None:
            number = rule["page_start"] - 1
        for index in range(start, following):
            number += 1
            expected = str(number)
            if rule["page_format"].casefold().endswith("roman"):
                expected = _roman(number)
                if rule["page_format"] == "lowerRoman":
                    expected = expected.lower()
            labels[index] = _number(pdf[index], rule["page_location"], clips[index].y0, clips[index].y1)
            report.check(f"PDF 第 {index + 1} 页", "印刷页码", labels[index] or "缺失", expected)
    return labels


def _toc(pdf, manuscript, entries, headings, labels, sections, clips):
    report = manuscript.report
    levels = manuscript.profile["toc"]["outline_levels"]
    expected = [info for info in manuscript.body_headings if manuscript.roles[info.role]["outline_level"] in levels]
    visible = []
    for i, (first, rule) in enumerate(sections):
        if rule["id"] == "toc" and first is not None and i + 1 < len(sections) and sections[i + 1][0] is not None:
            for page_index in range(first, sections[i + 1][0]):
                lines = pdf[page_index].get_text(clip=clips[page_index], sort=True).splitlines()
                for line in lines:
                    if match := re.fullmatch(r"(.+?)\s*\.{2,}\s*([IVXLCDMivxlcdm]+|\d+)\s*", line.strip()):
                        visible.append((_compact(match[1]), match[2]))
    # 点引导线在有些 PDF 中是图形，仍按 Word 缓存和 PDF 实际标题页核对。
    if visible:
        report.check("PDF 目录", "可见条目数量", len(visible), len(entries))
    for index, (item, title) in enumerate(zip(entries, expected), 1):
        where = f"目录第 {index} 项「{title.text[:20]}」"
        page = headings.get(title.paragraph._p)
        cached = item.text.rpartition("\t")[2]
        if page is None:
            report.check(where, "标题在 PDF 中的位置", "找不到", "存在")
            continue
        report.check(where, f"目录页码（PDF 第 {page + 1} 页）", cached, labels.get(page, "印刷页码缺失"))
        if index <= len(visible):
            report.check(where, "PDF 目录的可见页码与标题", visible[index - 1], (_compact(title.text), cached))


def _tables(manuscript, pages):
    info = {item.paragraph._p: item for item in manuscript.paragraphs}
    cursor = (0, 0)
    for i, table in enumerate(manuscript.document.tables, 1):
        where = f"第 {i} 张表格"
        direction = manuscript.profile["table"]["caption_position"] == "above"
        neighbour = next((node for node in table._tbl.itersiblings(preceding=direction)
                          if node.tag in (qn("w:p"), qn("w:tbl"))), None)
        caption = info.get(neighbour)
        english = None
        if caption and caption.role == "table_caption_en":
            english = caption
            caption = info.get(next(neighbour.itersiblings(preceding=True, tag=qn("w:p")), None))
        start = _look_for(pages, _compact(caption.text), cursor) if caption and caption.role == "table_caption" else None
        if start is None:
            manuscript.report.unverified.append(f"{where}的题注未在 PDF 定位，表格跨页情况无法核对。")
            continue
        if english:
            found = _look_for(pages, _compact(english.text), start)
            manuscript.report.check(where, "中英文表题同页", found is not None and found[0] == start[0], True)
        position = start
        row_pages = []
        for row in table.rows:
            marker = _compact("".join(cell.text for cell in row.cells))
            if not marker:
                continue
            found = _look_for(pages, marker, position)
            if found is None:
                break
            row_pages.append(found[0])
            position = found[0], found[1] + len(marker)
        else:
            if row_pages:
                manuscript.report.check(where, "题注和表格首尾在同页",
                                        f"PDF 第 {start[0] + 1}–{row_pages[-1] + 1} 页",
                                        f"PDF 第 {start[0] + 1}–{start[0] + 1} 页")
                cursor = position
                continue
        manuscript.report.unverified.append(f"{where}有行无法与 PDF 文字逐一对应，表格跨页情况需人工核对。")


def _equation_numbers(manuscript, pdf, clips):
    expected = {_compact(info.text) for info in manuscript.paragraphs if info.role == "equation" and info.text}
    if not expected:
        return
    numbering = _compact(manuscript.profile["numbering"]["equation"])
    pattern = re.compile(re.escape(numbering).replace(r"\{chapter\}", r"\d+").replace(r"\{n\}", r"\d+"))
    size = manuscript.roles["equation_number"]["size_pt"]
    margin = manuscript.profile["page"]["right_cm"] * 72 / 2.54
    flags = pymupdf.TEXTFLAGS_RAWDICT & ~pymupdf.TEXT_PRESERVE_IMAGES
    locations = defaultdict(list)
    for index, (page, clip) in enumerate(zip(pdf, clips, strict=True), 1):
        for block in page.get_text("rawdict", clip=clip, flags=flags)["blocks"]:
            for line in block.get("lines", ()):
                if not any(abs(span["size"] - size) <= 0.2 for span in line["spans"]):
                    continue
                glyphs = [(value, char["bbox"], span["size"])
                          for span in line["spans"] for char in span["chars"] for value in _compact(char["c"])]
                for match in pattern.finditer("".join(glyph[0] for glyph in glyphs)):
                    number = match[0]
                    number_glyphs = glyphs[match.start():match.end()]
                    if number in expected and all(abs(glyph[2] - size) <= 0.2 for glyph in number_glyphs):
                        edge = max(glyph[1][2] for glyph in number_glyphs)
                        locations[number].append((edge - (page.rect.width - margin), index))
    for number in sorted(expected):
        if not locations[number]:
            manuscript.report.check(f"PDF 公式{number}", "公式编号位置", "未定位", "可定位")
            continue
        delta, index = min(locations[number], key=lambda item: abs(item[0]))
        manuscript.report.check(f"PDF 第 {index} 页公式{number}", "编号与版心右边沿距离（磅）",
                                round(delta, 2), 0, tolerance=1)


def inspect(path, manuscript, entries, *, updated, pages_dir=None):
    with step("PDF 检查", combine=True):
        try:
            pdf = pymupdf.open(path)
        except (RuntimeError, ValueError) as error:
            raise ValueError(f"无法读取 PDF {path}。{error}") from error
    with pdf:
        if pages_dir is not None:
            pages_dir.mkdir()
        report = manuscript.report
        page_count = report.statistics["PDF 页数"] = len(pdf)
        layout = manuscript.profile["page"]
        factor = 72 / 2.54
        clips, body = [], []
        for index, page in enumerate(pdf, 1):
            if pages_dir is not None:
                with step("PDF 渲染为 PNG", detail=f"{page_count} 页", combine=True):
                    page.get_pixmap(dpi=110, alpha=False).save(pages_dir / f"page-{index:03}.png")
            with step("PDF 检查", combine=True):
                clip = pymupdf.Rect(0, layout["top_cm"] * factor - 1, page.rect.width,
                                    page.rect.height - layout["bottom_cm"] * factor + 1)
                clips.append(clip)
                text = _compact(page.get_text(clip=clip, sort=True))
                body.append(text)
                visible = bool(text) or any(pymupdf.Rect(image["bbox"]).intersects(clip) for image in page.get_image_info())
                if not visible:
                    visible = any(drawing["rect"].intersects(clip) for drawing in page.get_drawings())
                report.check(f"PDF 第 {index} 页", "空白页", not visible, False)
        with step("PDF 检查", combine=True):
            headings = _heading_pages(pdf, manuscript, body, clips)
            if updated:
                sections = _section_pages(manuscript, body, headings)
                labels = _page_numbers(pdf, manuscript, clips, sections)
                if manuscript.has_toc:
                    _toc(pdf, manuscript, entries, headings, labels, sections, clips)
                for info in manuscript.body_headings:
                    if manuscript.roles[info.role]["page_break_before"]:
                        page = headings.get(info.paragraph._p)
                        report.check(info.where, "标题在 PDF 页首",
                                     page is not None and body[page].startswith(_compact(info.text)), True)
            _equation_numbers(manuscript, pdf, clips)
            # PDF 的绘制顺序按单元格保留多行文字。按坐标排序会交错相邻单元格的内容。
            if not manuscript.profile["table"]["allow_split"]:
                _tables(manuscript, [_compact(page.get_text(clip=clip)) for page, clip in zip(pdf, clips, strict=True)])
