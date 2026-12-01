"""从 Word 文档读取图片宽度并写回 Markdown。"""

import re
from collections import Counter, defaultdict
from dataclasses import dataclass
from math import floor
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import BadZipFile

from docx import Document
from docx.opc.exceptions import PackageNotFoundError
from docx.oxml.ns import qn
from docx.shared import Twips

from .templates import read_mapping, template_path
from .manuscript import manuscript_files
from .postprocess.images import FIGURE_DESCRIPTION_PREFIX, width_fraction


_TOKEN = rb"""(?:[#.][^\s"'{}]+|[\w:-]+=(?:"(?:\\.|[^"\\])*"|'(?:\\.|[^'\\])*'|[^\s"'{}]+))"""
_IMAGE = re.compile(
    rb"(?<![^\r\n])(?:\xef\xbb\xbf)? {0,3}!\[(?:\\.|[^\[\]\\]|\[[^\[\]]*\])*\]\([^)]+\)"
    rb"\{(?P<attrs>\s*" + _TOKEN + rb"(?:\s+" + _TOKEN + rb")*\s*)\}[ \t]*(?=[\r\n]|$)"
)
_ATTRIBUTE = re.compile(_TOKEN)
_LABEL = re.compile(rb"#fig:[A-Za-z][A-Za-z0-9-]*")
_FENCE = re.compile(rb"(?:\xef\xbb\xbf)? {0,3}(`{3,}|~{3,})(.*)")
_PICTURE = "/".join(qn(name) for name in ("a:graphic", "a:graphicData", "pic:pic"))


@dataclass(frozen=True)
class Change:
    label: str
    old: str
    new: str
    file: str
    line: int


@dataclass(frozen=True)
class _Source:
    path: Path
    line: int
    start: int
    end: int
    width: str | None


@dataclass(frozen=True)
class _Picture:
    label: str
    name: str
    width: int
    text_width: int


def _text_blocks(content):
    fence = None
    offset, start, first_line = 0, 0, 1
    for number, raw in enumerate(content.splitlines(keepends=True), 1):
        marker = _FENCE.fullmatch(raw.rstrip(b"\r\n"))
        if fence is not None or marker or not raw.strip():
            if offset > start:
                yield start, first_line, content[start:offset]
            start, first_line = offset + len(raw), number + 1
        if marker:
            delimiter, suffix = marker.groups()
            if fence is None:
                fence = delimiter
            elif delimiter.startswith(fence) and not suffix.strip():
                fence = None
        offset += len(raw)
    if offset > start:
        yield start, first_line, content[start:offset]


def _source_figures(path, content):
    for offset, first_line, block in _text_blocks(content):
        for image in _IMAGE.finditer(block):
            attributes = image["attrs"]
            tokens = list(_ATTRIBUTE.finditer(attributes))
            labels = [token[0][1:].decode() for token in tokens if _LABEL.fullmatch(token[0])]
            widths = [token for token in tokens if token[0].startswith(b"width=")]
            if len(labels) != 1 or len(widths) > 1:
                continue
            base = offset + image.start("attrs")
            number = first_line + len(block[:image.start()].splitlines())
            if widths:
                token = widths[0]
                start, end = base + token.start() + len(b"width="), base + token.end()
                if content[start:start + 1] in (b'"', b"'"):
                    start, end = start + 1, end - 1
                yield labels[0], _Source(path, number, start, end, content[start:end].decode())
            else:
                insert = base + len(attributes.rstrip())
                yield labels[0], _Source(path, number, insert, insert, None)


def _pictures(document):
    sections = iter(document.sections)
    section = next(sections)
    for block in document._element.body:
        for drawing in block.iter(qn("wp:inline"), qn("wp:anchor")):
            if drawing.find(_PICTURE) is None:
                continue
            page, left, right = section.page_width, section.left_margin, section.right_margin
            text_width = page - left - right if None not in (page, left, right) else 0
            extent = drawing.find(qn("wp:extent"))
            width = int(extent.get("cx", "0")) if extent is not None else 0
            props = drawing.find(qn("wp:docPr"))
            descr = props.get("descr", "") if props is not None else ""
            label = ""
            if descr.startswith(FIGURE_DESCRIPTION_PREFIX + "fig:"):
                label = descr.removeprefix(FIGURE_DESCRIPTION_PREFIX)
            name = (props.get("title") or props.get("name")) if props is not None else ""
            yield _Picture(label, label or name or "未命名", width, text_width)
        if block.find(f"{qn('w:pPr')}/{qn('w:sectPr')}") is not None:
            section = next(sections)


def sync(docx: Path, folder: Path, *, dry_run: bool = False) -> tuple[list[Change], list[str]]:
    """按图标签同步宽度，返回变更和无法对应的图片。"""
    if not docx.is_file():
        raise FileNotFoundError(f"找不到 Word 文件 {docx}。")
    if not folder.is_dir():
        raise FileNotFoundError(f"找不到文稿目录 {folder}。")
    paths = manuscript_files(folder)
    if not paths:
        raise ValueError(f"{folder} 中没有按两位序号命名的 Markdown 文稿。")
    try:
        document = Document(docx)
    except (PackageNotFoundError, BadZipFile, KeyError) as error:
        raise ValueError(f"无法读取 DOCX {docx}。") from error
    metadata = read_mapping(folder / "meta.yaml")
    template = template_path(metadata.get("template"))
    default = read_mapping(template / "profile.yaml")["figure"]["default_width"]

    originals = {path: path.read_bytes() for path in paths}
    sources = defaultdict(list)
    for path, content in originals.items():
        for label, source in _source_figures(path, content):
            sources[label].append(source)

    pictures = list(_pictures(document))
    tag_counts = Counter(picture.label for picture in pictures)
    changes, unmatched = [], []
    edits = defaultdict(list)
    for index, picture in enumerate(pictures, 1):
        candidates = sources.get(picture.label, [])
        reason = None
        if not picture.label:
            reason = "DOCX 中没有 md2word 图标签"
        elif tag_counts[picture.label] > 1:
            reason = "DOCX 中图标签重复"
        elif len(candidates) != 1:
            reason = "Markdown 中找不到唯一对应的图"
        elif picture.width <= 0 or picture.text_width <= 0:
            reason = "无法确定图片或版心的宽度"
        if reason:
            unmatched.append(f"第 {index} 张图（{picture.name}），{reason}。")
            continue

        source, = candidates
        try:
            previous = width_fraction(source.width, default)
        except ValueError:
            previous = None
        # 编辑器保存时会将尺寸换算为缇，保留只发生舍入的原宽度。
        if previous is not None and abs(picture.width - round(previous * picture.text_width)) <= Twips(1):
            continue
        fraction = picture.width / picture.text_width
        percent = max(1, floor(fraction * 20 + 0.5)) * 5
        if previous == percent / 100:
            continue
        new = f"{percent}%"
        old = source.width if source.width is not None else f"未设置（默认 {default * 100:g}%）"
        changes.append(Change(picture.label, old, new, source.path.name, source.line))

        replacement = new.encode()
        if source.width is None:
            replacement = b" width=" + replacement
        edits[source.path].append((source.start, source.end, replacement))

    if edits and not dry_run:
        with TemporaryDirectory(prefix="md2word-width-", dir=folder) as temporary:
            staged = Path(temporary)
            for path, replacements in sorted(edits.items()):
                content = originals[path]
                for start, end, replacement in sorted(replacements, reverse=True):
                    content = content[:start] + replacement + content[end:]
                normalized = content.decode("utf-8").replace("\r\n", "\n")
                (staged / path.name).write_text(normalized, encoding="utf-8", newline="\n")
            for path in sorted(edits):
                if path.read_bytes() != originals[path]:
                    raise OSError(f"{path} 在同步期间被修改，无法写入。")
                (staged / path.name).replace(path)
    return changes, unmatched
