import json
import re
import shutil
import unicodedata
from collections import Counter
from dataclasses import dataclass, field
from io import BytesIO
from pathlib import Path, PurePosixPath
from tempfile import TemporaryDirectory
from typing import Any
from urllib.parse import unquote
from zipfile import BadZipFile

import yaml
from docx import Document
from docx.oxml.ns import qn
from lxml import etree
from PIL import Image

from .bibliography import render_bibliography
from .check.report import Issue, content_section
from .manuscript import HEADING_NUMBER
from .pandoc import plain_text as _text, run_pandoc
from .revisions import accepted_docx
from .timing import record_size, step

_Node = dict[str, Any]
_DASH = "-‐‑‒–—−－"
_NUMBER = rf"\d+(?:\s*[{re.escape(_DASH)}.．]\s*\d+)*"
_CITATION_NUMBERS = rf"\d+(?:\s*[{re.escape(_DASH)},，;；、]\s*\d+)*"
_BRACKETED_CITATION = rf"[\[［【]\s*(?P<cite>{_CITATION_NUMBERS})\s*[\]］】]"
_CAPTION = re.compile(
    rf"^(图|表|fig(?:ure)?\.?|table)\s*({_NUMBER})(?:[.:：、]?\s+|[:：、]\s*|$)(.*)$", re.I
)
_EQUATION_NUMBER = re.compile(rf"^[（(]\s*({_NUMBER})\s*[）)]$")
_EQUATION_TAG = re.compile(r"^\{#(eq:[a-zA-Z][a-zA-Z0-9-]*)\}$")
_REFERENCE = re.compile(
    rf"{_BRACKETED_CITATION}"
    rf"|(?:(?<!地)图|(?<![A-Za-z])(?:figure|fig\.?))\s*(?P<fig>{_NUMBER})"
    rf"|(?:表|(?<![A-Za-z])table)\s*(?P<tbl>{_NUMBER})"
    rf"|(?:公式|式|(?<![A-Za-z])(?:equation|eq\.?))\s*(?P<eq>[（(]\s*{_NUMBER}\s*[）)]|{_NUMBER})"
    rf"|[（(]\s*(?P<bare_eq>\d+\s*[{re.escape(_DASH)}]\s*\d+)\s*[）)]"
    rf"|(?:第\s*)?(?P<sec>\d+(?:[.．]\d+)*)\s*节",
    re.I,
)
_BIB_NUMBER = re.compile(r"^[\[［【]\s*(\d+)\s*[\]］】]\s*(.*)$")
_PARTS = {
    "摘要": "abstract", "中文摘要": "abstract", "abstract": "abstract-en", "英文摘要": "abstract-en",
    "关键词": "keywords", "keywords": "keywords-en", "key words": "keywords-en",
    "目录": "toc", "table of contents": "toc", "contents": "toc",
    "参考文献": "refs", "references": "refs", "bibliography": "refs", "works cited": "refs",
    "致谢": "thanks", "acknowledgement": "thanks", "acknowledgements": "thanks",
    "acknowledgment": "thanks", "acknowledgments": "thanks",
}
_ABSTRACT_PARTS = ("abstract", "keywords", "abstract-en", "keywords-en")
_INLINE_GROUPS = {"Emph", "Strong", "Superscript", "Subscript"}
_HTML_OBJECT = re.compile(r"(?ms)^<(figure|table)\b[^>]*>.*?^</\1>[ \t]*$")
_IMPORT_MATH = Path(__file__).with_name("filters") / "import-math.lua"
_CITATION_FIX = "在原稿参考文献里查这个编号，把对应文献导入 `refs.bib`，再把这里改为 `[@实际key]`。"


@dataclass
class _Chapter:
    file: str
    number: int
    blocks: list[_Node] = field(default_factory=list)


def _node(kind: str, content: Any) -> _Node:
    return {"t": kind, "c": content}


def _walk(value: Any, kind: str):
    if isinstance(value, dict):
        if value["t"] == kind:
            yield value
        yield from _walk(value.get("c"), kind)
    elif isinstance(value, list):
        for item in value:
            yield from _walk(item, kind)


def _plain_inlines(blocks: list[_Node]) -> list[_Node]:
    inlines = []
    for block in blocks:
        kind = block["t"]
        if kind in {"BulletList", "OrderedList"}:
            items = block["c"] if kind == "BulletList" else block["c"][1]
            content = _plain_inlines([child for item in items for child in item])
        elif kind in {"Para", "Plain"}:
            content = block["c"]
        else:
            content = [_node("Str", _text(block).strip())]
        if not content:
            continue
        if inlines:
            inlines.append({"t": "Space"})
        inlines.extend(content)
    return inlines


def _paragraph(text: str) -> _Node:
    return _node("Para", [_node("Str", text)])


def _raw(text: str, *, inline: bool = False) -> _Node:
    return _node("RawInline" if inline else "RawBlock", ["markdown", text if inline else text + "\n"])


def _number(text: str) -> str:
    return re.sub(r"[^\d]+", "-", unicodedata.normalize("NFKC", text)).strip("-")


def _style_blocks(blocks: list[_Node]):
    for block in blocks:
        if block["t"] != "Div":
            yield block
            continue
        attr, children = block["c"]
        style = dict(attr[2]).get("custom-style", "").casefold()
        if re.fullmatch(r"(?:toc|目录)\s*\d+", style):
            continue
        children = list(_style_blocks(children))
        if style in {"一级标题", "二级标题", "三级标题"}:
            level = ("一级标题", "二级标题", "三级标题").index(style) + 1
            yield _node("Header", [level, ["", [], []], _plain_inlines(children)])
            continue
        for child in children:
            if style == "公式":
                # Word 保存后会写出左缩进，Pandoc 可能把公式段读成块引语。
                quoted = child["t"] == "BlockQuote" and len(child["c"]) == 1
                paragraph = child["c"][0] if quoted else child
                if paragraph["t"] in {"Para", "Plain"} and paragraph["c"]:
                    first, *rest = paragraph["c"]
                    suffix = _text(rest).strip()
                    # 同段带右侧编号的公式会被 Pandoc 读为 InlineMath。
                    if first["t"] == "Math" and (not suffix or _EQUATION_NUMBER.fullmatch(suffix)):
                        first["c"][0] = {"t": "DisplayMath"}
                        child = paragraph
            if style and "_style" not in child:
                child["_style"] = style
            yield child


def _part(block: _Node) -> tuple[str, str]:
    if block["t"] not in {"Header", "Para", "Plain"}:
        return "", ""
    text = HEADING_NUMBER.sub("", _text(block).strip())
    head, *rest = re.split(r"[:：]", text, maxsplit=1)
    if not rest:
        head = re.sub(r"\s*[（(].*[）)]$", "", head)
    name = head.strip().casefold()
    if re.search(r"[\u3400-\u9fff]", name):
        name = re.sub(r"\s+", "", name)
    part = _PARTS.get(name, "")
    if block["t"] != "Header" and part in {"refs", "thanks", "toc"} and rest:
        return "", ""
    return part, "".join(rest).strip()


def _chapter_file(number: int, text: str) -> str:
    if number >= 99:
        raise ValueError("正文超过 98 章，无法使用两位文件序号。")
    name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "-", text).strip(" .")[:80].rstrip(" .") or "正文"
    return f"{number:02d}-{name}.md"


def _meta_text(meta: dict[str, _Node], key: str) -> str:
    value = meta.get(key, {})
    if value.get("t") == "MetaString":
        return value["c"].strip()
    if value.get("t") == "MetaList":
        return "，".join(_text(item).strip() for item in value["c"] if _text(item).strip())
    return _text(value.get("c")).strip()


def _toc_target(block: _Node) -> str:
    links = list(_walk(block, "Link"))
    if len(links) != 1 or not links[0]["c"][2][0].startswith("#"):
        return ""
    link = links[0]
    text = _text(block).strip()
    title = _text(link).strip()
    if title and text.startswith(title) and re.fullmatch(r"\d+|[IVXLCDM]+", text[len(title):].strip()):
        return link["c"][2][0][1:]
    return ""


def _split(ast: dict, properties: dict[str, str], fallback_title: str):
    blocks = list(_style_blocks(ast["blocks"]))
    metadata = ast["meta"]
    title = _meta_text(metadata, "title") or properties.get("title", "")
    chapters = []
    abstract = {part: [] for part in _ABSTRACT_PARTS}
    has_abstract = any(_part(block)[0] in abstract for block in blocks)
    has_thanks = False
    thanks = []
    references = []
    preamble = []
    toc_targets = set()
    part = ""
    chapter = None
    for block in blocks:
        kind = block["t"]
        block_part, rest = _part(block)
        if block_part:
            part = block_part
            has_thanks |= part == "thanks"
            if rest and part in abstract:
                abstract[part].append(_paragraph(rest))
            continue
        style = block.get("_style", "")
        if style in {"bibliography", "参考文献条目"}:
            part = "refs"
        if part == "toc":
            if target := _toc_target(block):
                toc_targets.add(target)
                continue
            part = "body" if chapter is not None else ""
        if kind in {"Para", "Plain"} and any(
            span["c"][0][0] in toc_targets for span in _walk(block, "Span")
        ):
            # 手工目录链接可以定位未套用标题样式的章标题。
            block = _node("Header", [1, ["", [], []], block["c"]])
            kind = "Header"
        if kind == "Header" and block["c"][0] == 1:
            heading = _text(block).strip()
            name = HEADING_NUMBER.sub("", heading).strip()
            title = title or name
            # 摘要前与文档题名相同的未编号标题用于封面。
            if not chapters and not part and heading == title and has_abstract:
                continue
            number = len(chapters) + 1
            chapter = _Chapter(_chapter_file(number, name), number, [block, *preamble])
            preamble.clear()
            chapters.append(chapter)
            part = "body"
        elif part in abstract:
            abstract[part].append(block)
        elif part == "refs":
            references.append(block)
        elif part == "thanks":
            thanks.append(block)
        elif chapter is not None and part == "body":
            chapter.blocks.append(block)
        elif part != "toc":
            if style == "title":
                title = title or _text(block).strip()
            else:
                preamble.append(block)

    if preamble:
        chapters.append(_Chapter("01-正文.md", 1, [_raw("# 正文"), *preamble]))
    if has_thanks:
        chapters.append(_Chapter("99-致谢.md", 99, [_raw("# 致谢 {.unnumbered}"), *thanks]))
    front = []
    for label, content in abstract.items():
        if not content:
            continue
        if label.startswith("keywords"):
            keywords = " ".join(_text(block) for block in content).strip().rstrip("。.")
            terms = re.split(r"[,，;；、]+", keywords)
            separator = ", " if label == "keywords-en" else "，"
            content = [_paragraph(separator.join(term.strip() for term in terms if term.strip()))]
        front.append(_node("Div", [["", [label], []], content]))
    if front:
        chapters.insert(0, _Chapter("00-摘要.md", 0, front))
    meta = {
        "title": title or fallback_title,
        "author": _meta_text(metadata, "author") or properties.get("author", ""),
        "template": "华理毕业论文",
    }
    if title_en := _meta_text(metadata, "title-en"):
        meta["title-en"] = title_en
    return meta, chapters, references


def _bibliography_entries(blocks: list[_Node]) -> dict[int, str]:
    entries: dict[int, str] = {}
    numbered = any(block["t"] == "OrderedList" or _BIB_NUMBER.match(_text(block).strip()) for block in blocks)
    last_number = None
    for block in blocks:
        if block["t"] == "OrderedList":
            (start, *_), items = block["c"]
            candidates = [(start + index, _text(_plain_inlines(item)).strip()) for index, item in enumerate(items)]
        else:
            line = _text(block).strip()
            if not line:
                continue
            match = _BIB_NUMBER.fullmatch(line)
            if match:
                candidates = [(int(match[1]), match[2])]
            elif numbered and last_number is not None:
                entries[last_number] += " " + line
                continue
            else:
                candidates = [(max(entries, default=0) + 1, line)]
        for number, content in candidates:
            if number in entries:
                entries[number] += " " + content
            else:
                entries[number] = content
            last_number = number
    return entries


def _table_rows(table: _Node) -> list:
    _, _, _, head, bodies, foot = table["c"]
    return [*head[1], *(row for body in bodies for row in (*body[2], *body[3])), *foot[1]]


def _pipe_table(table: _Node) -> None:
    columns = [[{"t": "AlignDefault"}, {"t": "ColWidthDefault"}] for _ in table["c"][2]]
    occupied_until = [0] * len(columns)
    output = []
    for row_number, (_, cells) in enumerate(_table_rows(table), start=1):
        row = [[["", [], []], {"t": "AlignDefault"}, 1, 1, []] for _ in columns]
        offset = 0
        for _, _, rowspan, colspan, blocks in cells:
            while offset < len(columns) and occupied_until[offset] >= row_number:
                offset += 1
            if offset == len(columns):
                break
            inlines = _plain_inlines(blocks)
            if inlines:
                row[offset][-1] = [_node("Plain", inlines)]
            for column in range(offset, min(offset + colspan, len(columns))):
                occupied_until[column] = row_number + rowspan - 1
            offset += colspan
        output.append([["", [], []], row])
    table["c"] = [
        ["", [], []], [None, []], columns, [["", [], []], output[:1]],
        [[["", [], []], 0, [], output[1:]]], [["", [], []], []],
    ]


def _object_kind(block: _Node) -> str:
    if block["t"] == "Table":
        return "tbl"
    if block["t"] in {"Figure", "Para", "Plain"} and next(_walk(block, "Image"), None):
        return "fig"
    return ""


def _line_end(inlines: list[_Node], start: int) -> int:
    return next((i for i in range(start, len(inlines)) if inlines[i]["t"] == "LineBreak"), len(inlines))


def _clean_caption(text: str) -> tuple[str, str]:
    text = re.sub(r"\s*\{#(?:fig|tbl):[^}]+\}$", "", text)
    text = re.sub(r'\s*\{custom-style="[^"]+"\}$', "", text).strip()
    if match := _CAPTION.fullmatch(text):
        return _number(match[2]), match[3].strip()
    return "", text


def _caption(block: _Node) -> tuple[str, str, str] | None:
    if block["t"] not in {"Para", "Plain"} or _object_kind(block):
        return None
    title = _text(block).strip()
    style = block.get("_style", "")
    if match := _CAPTION.fullmatch(title):
        if not style and title.endswith(("。", "？", "！", ".", "?", "!")):
            return None
        kind = "tbl" if match[1].casefold() in {"表", "table"} else "fig"
        return kind, _number(match[2]), match[3].strip()
    if style in {"image caption", "figure caption", "图题", "图名"}:
        return "fig", "", title
    if style in {"table caption", "表名", "表题"}:
        return "tbl", "", title
    return None


def _caption_lines(block: _Node):
    if block["t"] in {"Para", "Plain"}:
        inlines = block["c"]
        cut = _line_end(inlines, 0)
        if cut < len(inlines):
            first = {**block, "c": inlines[:cut]}
            second = {**block, "c": inlines[cut + 1:]}
            if _caption(first) and _caption(second):
                yield first
                yield second
                return
    yield block


def _read_markdown(markdown: str, work: Path) -> dict:
    # 带自定义样式的题注可能使 Pandoc 在 Markdown 中用 HTML 表示整张图或表。
    fragments = {}

    def detach(match: re.Match) -> str:
        key = f"md2word-html-{len(fragments)}"
        fragments[key] = match[0]
        return f"<!--{key}-->"

    markdown = _HTML_OBJECT.sub(detach, markdown)
    with step("Pandoc 读取 Markdown"):
        ast = json.loads(run_pandoc("-f", "markdown", "-t", "json", source=markdown, cwd=work))
    if not fragments:
        return ast
    source = "\n".join(f'<div id="{key}">\n{fragment}\n</div>' for key, fragment in fragments.items())
    with step("Pandoc 读取 HTML"):
        html = json.loads(run_pandoc("-f", "html", "-t", "json", source=source, cwd=work))
    restored = {block["c"][0][0]: block["c"][1] for block in html["blocks"] if block["t"] == "Div"}

    def expand(blocks: list[_Node]):
        for block in blocks:
            if block["t"] == "Div":
                block["c"][1] = list(expand(block["c"][1]))
            if block["t"] == "RawBlock" and block["c"][0] == "html":
                key = block["c"][1].strip().removeprefix("<!--").removesuffix("-->")
                if key in restored:
                    yield from restored[key]
                    continue
            yield block

    ast["blocks"] = list(expand(ast["blocks"]))
    return ast


def _preserve_crops(path: Path) -> list[str]:
    document = Document(path)
    changed = False
    warnings = []
    for fill in document._element.body.xpath(".//pic:blipFill[a:srcRect]"):
        crop = fill.find(qn("a:srcRect"))
        blip = fill.find(qn("a:blip"))
        source = document.part.related_parts.get(blip.get(qn("r:embed"))) if blip is not None else None
        if not crop.attrib or source is None:
            continue
        try:
            fractions = []
            for edge in ("l", "t", "r", "b"):
                raw = crop.get(edge, "0")
                fractions.append(float(raw[:-1]) / 100 if raw.endswith("%") else int(raw) / 100000)
            if not any(fractions):
                continue
            left, top, right, bottom = fractions
            with Image.open(BytesIO(source.blob)) as image:
                width, height = image.size
                box = (round(width * left), round(height * top),
                       round(width * (1 - right)), round(height * (1 - bottom)))
                if not (0 < box[2] - box[0] <= 2 * width and 0 < box[3] - box[1] <= 2 * height):
                    raise ValueError("裁剪后的尺寸无效")
                stream = BytesIO()
                image.convert("RGBA").crop(box).save(stream, format="PNG")
            relationship, _ = document.part.get_or_add_image(stream)
        except (OSError, ValueError, OverflowError, Image.DecompressionBombError) as error:
            warnings.append(f"图片 {source.partname} 的裁剪未能保留。{error}")
            continue
        blip.set(qn("r:embed"), relationship)
        fill.remove(crop)
        changed = True
    if changed:
        document.save(path)
    return warnings


class _Import:
    def __init__(self, work: Path, output: Path, references: dict[int, str]):
        self.work = work
        self.output = output
        self.references = references
        self.objects: dict[tuple[str, str], dict[int, str | None]] = {}
        self.counts: Counter[tuple[str, int]] = Counter()
        self.labels: set[str] = set()
        self.messages: list[tuple[str, str]] = []
        self.issues: list[Issue] = []

    def marker(self, message: str, fix: str) -> str:
        # 将临时标记随内容交给 Pandoc，以成稿中的实际行号定位问题。
        self.messages.append((message, fix))
        return f"\ue000{len(self.messages) - 1}\ue001"

    def label(self, kind: str, chapter: int, number: str, *, explicit: str = "") -> tuple[str, int, str]:
        self.counts[kind, chapter] += 1
        position = self.counts[kind, chapter]
        number = number or f"{chapter}-{position}"
        base = explicit or f"{kind}:auto-{number}"
        label, suffix = base, 1
        while label in self.labels:
            suffix += 1
            label = f"{base}-{suffix}"
        self.labels.add(label)
        chapters = self.objects.setdefault((kind, number), {})
        if chapter in chapters:
            chapters[chapter] = None
            marker = self.marker(f"原稿 {kind} 编号 {number} 重复",
                                 f"对照原稿确定指向此处的引用，把它们改为 `[@{label}]`。")
        else:
            chapters[chapter] = label
            marker = ""
        return label, position, marker

    def headings(self, chapter: _Chapter) -> None:
        secondary = tertiary = 0
        for block in chapter.blocks:
            if block["t"] != "Header":
                continue
            level, attr, inlines = block["c"]
            level = min(level, 3)
            original = _text(inlines).strip()
            prefix = HEADING_NUMBER.match(original)
            title = HEADING_NUMBER.sub("", original).strip() or "章节"
            if level == 2:
                secondary += 1
                tertiary = 0
            elif level == 3:
                tertiary += 1
            number = str(chapter.number)
            if level >= 2:
                number += f"-{max(secondary, 1)}"
            if level == 3:
                number += f"-{tertiary}"
            if prefix and (old := re.match(_NUMBER, prefix[0])):
                number = _number(old[0])
            existing = attr[0] if re.fullmatch(r"sec:[a-zA-Z][a-zA-Z0-9-]*", attr[0]) else ""
            label, _, marker = self.label("sec", chapter.number, number, explicit=existing)
            block["c"] = [level, [label, [], []], [_node("Str", title + marker)]]

    @step("导出图片", combine=True)
    def image(self, image: _Node, chapter: int, number: str, caption: str, *, embedded: bool = False) -> _Node:
        label, serial, marker = self.label("fig", chapter, number)
        _, alt, (location, _) = image["c"]
        caption = caption or _text(alt).strip()
        if not caption or caption.lower() in {"image", "picture", "图片"}:
            caption = "图片"
            marker += self.marker("无法识别图片的题注", "查看原稿对应图，把图名填入图片链接的方括号内，保留链接和标签。")
        caption = re.sub(r"([\\\[\]])", r"\\\1", caption)
        source = (self.work / Path(PurePosixPath(unquote(location)))).resolve()
        if not source.is_relative_to(self.work / "extracted") or not source.is_file():
            marker += self.marker(f"找不到 Word 中的图片 {location}",
                                  f"从原稿导出对应图片到 `img/`，把这一行改成图片链接并补 `{{#{label}}}`。")
            return _node("Str", caption + marker) if embedded else _paragraph(caption + marker)
        directory = self.output / "img"
        suffix = source.suffix.lower()
        base = f"fig-{chapter}-{serial}"
        if suffix in {".png", ".jpg", ".jpeg"}:
            destination = directory / (base + (".jpg" if suffix == ".jpeg" else suffix))
            shutil.copyfile(source, destination)
        else:
            destination = directory / (base + ".png")
            try:
                with Image.open(source) as asset:
                    dpi = asset.info.get("dpi")
                    options = {"dpi": dpi} if dpi else {}
                    asset.convert("RGBA").save(destination, **options)
            except (Image.DecompressionBombError, OSError, ValueError):
                destination.unlink(missing_ok=True)
                extension = suffix if re.fullmatch(r"\.[a-z0-9]+", suffix) else ".bin"
                destination = directory / (base + extension)
                shutil.copyfile(source, destination)
                marker += self.marker(f"图片格式 {extension} 需人工转换",
                                      f"从原稿把该图片导出为 `img/{base}.png`，本行改为图片链接 `![图名](img/{base}.png){{#{label}}}`。")
                return _raw(f"[{caption}](img/{destination.name}){marker}", inline=embedded)
        if embedded:
            marker += self.marker("图片位于列表、表格或注释中，已保存为链接",
                                  f"把图片链接移到当前列表、表格或注释之后。单独成段写 `![图名](img/{destination.name}){{#{label}}}`。")
            return _raw(f"[{caption}](img/{destination.name}){marker}", inline=True)
        return _raw(f"![{caption}](img/{destination.name}){{#{label}}}{marker}")

    def restore_objects(self, chapter: _Chapter) -> None:
        blocks = [
            piece for block in chapter.blocks for piece in _caption_lines(block)
            if piece["t"] not in {"HorizontalRule", "RawBlock"} or piece.get("c", [""])[0] == "markdown"
        ]
        blocks = [
            block for block in blocks
            if block["t"] not in {"Para", "Plain"} or _text(block).strip() or _object_kind(block)
        ]
        captions = {}
        consumed = set()
        for index, block in enumerate(blocks):
            if caption := _caption(block):
                direction = 1 if caption[0] == "tbl" else -1
                for target in (index + direction, index - direction):
                    if 0 <= target < len(blocks) and target not in captions:
                        if _object_kind(blocks[target]) == caption[0]:
                            captions[target] = caption[1:]
                            consumed.add(index)
                            break
                else:
                    text = _text(block).strip()
                    if not text.endswith(("。", ".", "？", "！", "?", "!")):
                        fix = ("找到原稿对应图片，把该行图名移入图片链接的方括号。" if caption[0] == "fig"
                               else "找到原稿对应表格，把该行移到表格上方并写成 `: 表名 {#tbl:唯一短名}`。")
                        marker = self.marker(f"无法识别题注所对应的对象「{text}」", fix)
                        blocks[index] = _raw(text + marker)
        restored = []
        for index, block in enumerate(blocks):
            if index in consumed:
                continue
            kind = _object_kind(block)
            if kind == "fig":
                internal = _text(block["c"][1][1]).strip() if block["t"] == "Figure" else ""
                number, title = captions.get(index, _clean_caption(internal))
                for ordinal, image in enumerate(_walk(block, "Image")):
                    caption = _clean_caption(_text(image["c"][1]).strip())
                    image_number = number if ordinal == 0 else ""
                    image_title = title if ordinal == 0 else ""
                    restored.append(self.image(
                        image, chapter.number, image_number or caption[0], image_title or caption[1]
                    ))
                if block["t"] != "Figure":
                    remaining = [
                        item for item in block["c"]
                        if not next(_walk(item, "Image"), None)
                    ]
                    if _text(remaining).strip():
                        restored.append(_node("Para", remaining))
            elif kind == "tbl":
                number, caption = captions.get(index, _clean_caption(_text(block["c"][1][1]).strip()))
                label, _, marker = self.label("tbl", chapter.number, number)
                if not caption:
                    caption = "表格"
                    marker += self.marker("无法识别表格的题注", "查看原稿对应表，把 `: ` 后的临时表名换成原标题，保留标签。")
                restored.append(_raw(f": {caption} {{#{label}}}{marker}"))
                _pipe_table(block)
                restored.append(block)
            elif block.get("_style") in {"table note", "表注"} or (
                index > 0 and blocks[index - 1]["t"] == "Table"
                and re.match(r"^(?:备注|注|notes?)[:：]", _text(block).strip(), re.I)
            ):
                restored.append(_node("Div", [["", ["table-note"], []], [block]]))
            elif block["t"] in {"Para", "Plain"}:
                inlines = block["c"]
                if inlines and inlines[0]["t"] == "Math":
                    trailing = _text(inlines[1:_line_end(inlines, 1)]).strip()
                    if not trailing or _EQUATION_NUMBER.fullmatch(trailing) or _EQUATION_TAG.fullmatch(trailing):
                        inlines[0]["c"][0]["t"] = "DisplayMath"
                if any(item["t"] == "Math" and item["c"][0]["t"] == "DisplayMath" for item in inlines):
                    restored.extend(self.formulas(blocks, index, consumed, chapter.number))
                else:
                    restored.append(block)
            else:
                restored.append(block)
        chapter.blocks = restored

    def formulas(self, blocks: list[_Node], index: int, consumed: set[int], chapter: int):
        inlines = blocks[index]["c"]
        start = 0
        for position, inline in enumerate(inlines):
            if inline["t"] != "Math" or inline["c"][0]["t"] != "DisplayMath":
                continue
            if _text(inlines[start:position]).strip():
                yield _node("Para", inlines[start:position])
            end = next(
                (i for i in range(position + 1, len(inlines))
                 if inlines[i]["t"] == "Math" and inlines[i]["c"][0]["t"] == "DisplayMath"),
                len(inlines),
            )
            line_end = min(end, _line_end(inlines, position + 1))
            trailing = _text(inlines[position + 1:line_end]).strip()
            number = _EQUATION_NUMBER.fullmatch(trailing)
            tag = _EQUATION_TAG.fullmatch(trailing)
            start = position + 1
            if number or tag:
                start = min(line_end + 1, end)
            elif not trailing and line_end == end == len(inlines) and index + 1 < len(blocks):
                following = blocks[index + 1]
                if following["t"] in {"Para", "Plain"}:
                    adjacent = _text(following).strip()
                    number = _EQUATION_NUMBER.fullmatch(adjacent)
                    tag = _EQUATION_TAG.fullmatch(adjacent)
                    if number or tag:
                        consumed.add(index + 1)
            suffix = ""
            if number or tag:
                label, _, marker = self.label(
                    "eq", chapter, _number(number[1]) if number else "", explicit=tag[1] if tag else ""
                )
                suffix = f" {{#{label}}}{marker}"
            yield _raw(f"$$\n{inline['c'][1].strip()}\n$$" + suffix)
        if _text(inlines[start:]).strip():
            yield _node("Para", inlines[start:])

    def citation(self, value: str) -> str | None:
        value = unicodedata.normalize("NFKC", value)
        value = re.sub(f"[{re.escape(_DASH)}]", "-", value)
        numbers = []
        for token in re.split(r"[,;、]", value):
            parts = re.split(r"\s*-\s*", token.strip())
            if any(not item or len(item) > 7 for item in parts) or len(parts) > 2:
                return None
            start, end = int(parts[0]), int(parts[-1])
            if end < start or end - start >= len(self.references):
                return None
            numbers.extend(range(start, end + 1))
        if not all(number in self.references for number in numbers):
            return None
        return "[" + "; ".join(f"@ref{number}" for number in numbers) + "]"

    def replace_text(self, text: str, chapter: int):
        start = 0
        for match in _REFERENCE.finditer(text):
            if match.start() > start:
                yield _node("Str", text[start:match.start()])
            kind = match.lastgroup
            if kind == "cite":
                replacement = self.citation(match[kind])
            else:
                matches = self.objects.get(("eq" if kind == "bare_eq" else kind, _number(match[kind])), {})
                label = matches.get(chapter)
                if chapter not in matches and len(matches) == 1:
                    label = next(iter(matches.values()))
                replacement = f"[@{label}]" if label else None
            if replacement:
                yield _raw(replacement, inline=True)
            else:
                marker = ""
                if kind != "bare_eq":
                    fix = (_CITATION_FIX if kind == "cite"
                           else "在原稿中找到该编号对应的对象，把这里的手写编号替换为 `[@实际标签]`。")
                    marker = self.marker(f"对不上的引用「{match[0]}」", fix)
                yield _node("Str", match[0] + marker)
            start = match.end()
        if start < len(text):
            yield _node("Str", text[start:])

    def unstyled(self, inlines: list[_Node]):
        for inline in inlines:
            kind, content = inline["t"], inline.get("c")
            if kind in {"Span", "Underline", "SmallCaps", "Strikeout"} or (
                kind == "Link" and content[2][0].startswith("#")
            ):
                yield from self.unstyled(content[1] if kind in {"Span", "Link"} else content)
            else:
                yield inline

    def inlines(self, inlines: list[_Node], chapter: int) -> list[_Node]:
        normalized = []
        plain = ""
        for inline in self.unstyled(inlines):
            kind, content = inline["t"], inline.get("c")
            if kind in {"Str", "Space", "SoftBreak", "LineBreak"}:
                plain += content if kind == "Str" else " "
                continue
            preceding = plain
            if not normalized:
                plain = plain.lstrip(" \t\u3000")
            normalized.extend(self.replace_text(plain, chapter))
            plain = ""
            if kind == "Superscript":
                superscript = _text(content).strip()
                bracketed = re.fullmatch(_BRACKETED_CITATION, superscript)
                numeric = re.fullmatch(_CITATION_NUMBERS, superscript)
                lone_variable = re.search(r"(?:^|[^A-Za-z0-9])[A-Za-z]$", preceding)
                if bracketed or (numeric and not lone_variable):
                    citation = self.citation(bracketed["cite"] if bracketed else superscript)
                    if citation:
                        normalized.append(_raw(citation, inline=True))
                        continue
                    normalized.append(inline)
                    normalized.append(_node("Str", self.marker(f"对不上的上标引用「{superscript}」", _CITATION_FIX)))
                    continue
            if kind in _INLINE_GROUPS:
                inline["c"] = self.inlines(content, chapter)
            elif kind == "Link":
                content[0] = ["", [], []]
                content[1] = self.inlines(content[1], chapter)
            elif kind == "Image":
                number, caption = _clean_caption(_text(content[1]).strip())
                inline = self.image(inline, chapter, number, caption, embedded=True)
            elif kind == "Note":
                self.rewrite(content, chapter)
            elif kind == "RawInline" and content[0] == "html":
                continue
            normalized.append(inline)
        if not normalized:
            plain = plain.lstrip(" \t\u3000")
        normalized.extend(self.replace_text(plain.rstrip(), chapter))
        return normalized

    def rewrite(self, blocks: list[_Node], chapter: int) -> None:
        for block in blocks:
            kind, content = block["t"], block.get("c")
            if kind in {"Para", "Plain"}:
                block["c"] = self.inlines(content, chapter)
            elif kind == "Div":
                self.rewrite(content[1], chapter)
            elif kind == "BlockQuote":
                self.rewrite(content, chapter)
            elif kind in {"BulletList", "OrderedList"}:
                for item in content if kind == "BulletList" else content[1]:
                    self.rewrite(item, chapter)
            elif kind == "Table":
                for _, cells in _table_rows(block):
                    for *_, cell in cells:
                        self.rewrite(cell, chapter)

    def write(self, chapter: _Chapter, api_version: list[int]) -> None:
        self.rewrite(chapter.blocks, chapter.number)
        ast = {"pandoc-api-version": api_version, "meta": {}, "blocks": chapter.blocks}
        with step("Pandoc 输出 Markdown", combine=True):
            markdown = run_pandoc(
                "-f", "json", "-t", "markdown-grid_tables-multiline_tables-simple_tables",
                "--wrap=none", "--markdown-headings=atx", source=json.dumps(ast, ensure_ascii=False),
            ).strip()
        lines = []
        for number, line in enumerate(markdown.splitlines(), start=1):
            for marker in re.findall(r"\ue000(\d+)\ue001", line):
                message, fix = self.messages[int(marker)]
                self.issues.append(Issue(chapter.file, number, message, "", fix))
            lines.append(re.sub(r"\ue000\d+\ue001", "", line).rstrip())
        (self.output / chapter.file).write_text("\n".join(lines) + "\n", encoding="utf-8", newline="\n")


def _import_size(chapters, references, images):
    blocks = [chapter.blocks for chapter in chapters]
    return {
        "段落数": sum(1 for kind in ("Para", "Plain", "Header") for _ in _walk(blocks, kind)),
        "图片数": sum(path.is_file() for path in images.iterdir()),
        "表格数": sum(1 for _ in _walk(blocks, "Table")),
        "公式数": (sum(block["c"][1].startswith("$$\n") for block in _walk(blocks, "RawBlock"))
                + sum(math["c"][0]["t"] == "DisplayMath" for math in _walk(blocks, "Math"))),
        "参考文献数": len(references),
    }


def convert(source: Path, output: Path) -> int:
    source, output = source.resolve(), output.resolve()
    if source.suffix.lower() != ".docx" or not source.is_file():
        raise ValueError(f"找不到可读取的 .docx 文件 {source}。")
    if output.exists() and (not output.is_dir() or any(output.iterdir())):
        raise FileExistsError(f"输出目录 {output} 已有内容，请指定新目录或空目录。")

    output.parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(prefix="md2word-import-", dir=output.parent) as working:
        work = Path(working).resolve()
        cleaned = work / "accepted.docx"
        with step("接受修订"):
            try:
                properties = accepted_docx(source, cleaned)
            except (BadZipFile, etree.XMLSyntaxError) as error:
                raise ValueError(f"无法读取 Word 文档 {source}。") from error
        with step("保留图片裁剪"):
            crop_warnings = _preserve_crops(cleaned)
        with step("Pandoc 转换 DOCX"):
            markdown = run_pandoc(
                cleaned, "-f", "docx+styles", "-t", "markdown", "--standalone", "--wrap=none",
                "--markdown-headings=atx", "--extract-media=extracted", "--lua-filter", _IMPORT_MATH, cwd=work,
            )
        with step("规范化 Markdown"):
            ast = _read_markdown(markdown, work)
        with step("拆分章节"):
            meta, chapters, reference_blocks = _split(ast, properties, source.stem)
            references = _bibliography_entries(reference_blocks)
        staging = work / "output"
        (staging / "img").mkdir(parents=True)
        importer = _Import(work, staging, references)
        with step("规范化标题、题注和公式"):
            for chapter in chapters:
                importer.headings(chapter)
                importer.restore_objects(chapter)
        with step("写出各章 Markdown"):
            for chapter in chapters:
                importer.write(chapter, ast["pandoc-api-version"])
        with step("写文稿元数据和参考文献"):
            bibliography, entries = render_bibliography(references)
            (staging / "refs.bib").write_text(bibliography, encoding="utf-8", newline="\n")
            (staging / "meta.yaml").write_text(
                yaml.safe_dump(meta, allow_unicode=True, sort_keys=False), encoding="utf-8", newline="\n",
            )
        with step("写 from-docx 报告"):
            for line, number in entries:
                importer.issues.append(Issue("refs.bib", line, f"文献 [{number}] 无法拆分，原文已存入 note", "",
                                             f"用 `note` 中的原文核对并补全 BibTeX 字段，保留 key `ref{number}`，核对完成后删掉 `TODO` 行。"))
            for message in crop_warnings:
                importer.issues.append(Issue(source.name, 0, message, "",
                                             "从原 Word 导出该图的可见区域为 PNG，用它替换转写目录中 `img/` 下的对应图片。"))
            report = [f"待人工核对 {len(importer.issues)} 项。", "", *content_section(importer.issues),
                      "", "## 统计", "", f"- Markdown 文件数 {len(chapters)}", f"- 参考文献数 {len(references)}"]
            (staging / "from-docx报告.md").write_text("\n".join(report) + "\n", encoding="utf-8", newline="\n")
        record_size(lambda: _import_size(chapters, references, staging / "img"))
        with step("放置转写文稿"):
            if output.is_dir():
                output.rmdir()
            staging.rename(output)
    return len(importer.issues)
