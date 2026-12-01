import re
from collections import defaultdict
from dataclasses import dataclass, field
from pathlib import Path

import yaml

from ..manuscript import HEADING_NUMBER, bibliography_keys, manuscript_files, subdocuments
from ..templates import read_mapping, template_path
from .report import Issue

_LABEL = re.compile(r"\{#((?:fig|tbl|eq|sec):[A-Za-z][A-Za-z0-9-]*)(?=[\s}])")
_CITATIONS = re.compile(r"\[[^\[\]]*@[\w][^\[\]]*\]")
_KEY = re.compile(r"(?<![\w@])@([\w][\w:.+/-]*)")
_IMAGE = re.compile(r"!\[(?P<alt>(?:\\.|[^\]\\])*)\]\([^)]+\)")
_TABLE_SEPARATOR = re.compile(r"^\|(?:\s*:?-+:?\s*\|)+$")
_ABSTRACT = re.compile(r"^:::\s+abstract\s*$")
_KEYWORDS = re.compile(r"^:::\s+(keywords(?:-en)?)\s*$")
_EN_CAPTION = re.compile(r'\ben\s*=\s*"((?:\\.|[^"\\])*)"')
ENGLISH_CAPTION_FIX = '在题注的花括号内、标签后加 `en="英文题注"`，引号内填写该图表的英文名称。'


@dataclass
class SourceLocations:
    labels: dict[str, list[tuple[str, int]]] = field(default_factory=lambda: defaultdict(list))
    references: dict[str, list[tuple[str, int]]] = field(default_factory=lambda: defaultdict(list))
    images: dict[str, list[tuple[str, int]]] = field(default_factory=lambda: defaultdict(list))
    abstract: tuple[str, int] | None = None


def unused_label(base, labels):
    label, suffix = base, 2
    while label in labels:
        label = f"{base}-{suffix}"
        suffix += 1
    return label


def reference_fix(key):
    kind = {"fig": "图片", "tbl": "表题", "eq": "公式", "sec": "标题"}.get(key.partition(":")[0], "对象")
    return f"给对应{kind}加 `{{#{key}}}`，或把 `@{key}` 改成该{kind}已有的标签。"


def chapter_issues(expected, actual):
    missing = [chapter for chapter in expected if chapter not in actual]
    extra = [chapter for chapter in dict.fromkeys(actual) if chapter not in expected]
    for chapter in missing:
        yield "缺少必需章节", chapter
    for chapter in extra:
        yield "多出一级章节", chapter
    if not missing and not extra and actual != expected:
        yield "章节顺序不符", " → ".join(actual)


def chapter_fix(kind, title, required, generated_title=None):
    chapters = [item for item in required if item != generated_title]
    order = " → ".join(chapters)
    if kind == "多出一级章节":
        return f"将 `# {title}` 改为 `## {title}`，并移到对应的必需章节下。"
    if kind == "缺少必需章节":
        if title == generated_title:
            return "将引用文献的 BibTeX 条目补入 `refs.bib`，重新生成文末的参考文献。"
        filename = f"{chapters.index(title) + 1:02}-{title}.md"
        return f"新建 `{filename}`，首行写 `# {title}`，用已有资料补正文。将章节文件的两位序号排成 `{order}`。"
    return f"按 `{order}` 重排一级标题。章节分文件时调整文件名的两位序号。"


def lint(folder: Path, *, profile=None, parts=None, locations=None) -> list[Issue]:
    if not folder.is_dir():
        raise FileNotFoundError(f"找不到文稿目录 {folder}。")
    paths = manuscript_files(folder)
    if not paths:
        raise ValueError(f"{folder} 中没有按两位序号命名的 Markdown 文稿。")

    if profile is None:
        meta = folder / "meta.yaml"
        metadata = yaml.safe_load(meta.read_text(encoding="utf-8-sig")) if meta.is_file() else {}
        name = (metadata or {}).get("template", "华理毕业论文")
        profile = template_path(name) / "profile.yaml"
        profile = read_mapping(profile)
    abstract_rules = profile["abstract"]
    check_keywords = abstract_rules.get("check_content", True)
    bilingual = profile.get("caption", {}).get("bilingual", False)
    bib_keys = bibliography_keys(folder)
    issues = []
    if profile.get("subdocuments"):
        parts = subdocuments(folder) if parts is None else parts
        texts = [(part.path, part.content, part.header_lines) for part in parts]
        for part in parts:
            for key in ("title", "author-info", "source"):
                if not part.value(key):
                    value = {"title": "译文题名", "author-info": "原文作者及单位", "source": "原文在 refs.bib 中的 key"}[key]
                    issues.append(Issue(part.path.name, 1, "译文缺少 front matter 字段", key,
                                        f"在文件开头的 `---` 块内补 `{key}: {value}`，填写对应的实际值。"))
            if (source := part.value("source")) and source not in bib_keys:
                issues.append(Issue(part.path.name, 1, "译文 source 不在 refs.bib", source,
                                    f"把 `source: {source}` 改成原文在 `refs.bib` 中的 key。缺条目时先导入原文的 BibTeX。"))
    else:
        texts = [(path, path.read_text(encoding="utf-8-sig"), 0) for path in paths]
    labels = {label for _, text, _ in texts for label in _LABEL.findall(text)}
    suggestions = labels.copy()
    chapters = []
    for path, text, offset in texts:
        keywords = None
        terms = []
        lines = text.splitlines()
        for index, line in enumerate(lines, start=1):
            number = index + offset
            position = (path.name, number)
            stripped = line.strip()
            if locations is not None:
                for label in _LABEL.findall(line):
                    locations.labels[label].append(position)
                if locations.abstract is None and _ABSTRACT.fullmatch(stripped):
                    locations.abstract = position
            if check_keywords and (match := _KEYWORDS.fullmatch(stripped)):
                keywords = (number, match[1])
                terms = []
            elif keywords and stripped == ":::":
                start, language = keywords
                separator = abstract_rules["keywords_en_separator" if language == "keywords-en"
                                           else "keywords_zh_separator"].strip()
                count = len([term for term in " ".join(terms).split(separator) if term.strip()])
                minimum, maximum = abstract_rules["keywords_min"], abstract_rules["keywords_max"]
                if count < minimum or count > maximum:
                    fix = f"从稿件中补 {minimum - count} 个主题词" if count < minimum else f"删去 {count - maximum} 个次要关键词"
                    issues.append(Issue(path.name, start, "关键词数量不符", f"{count} 个，应为 {minimum}–{maximum} 个",
                                        f"{fix}，用 `{separator}` 分隔。"))
                keywords = None
            elif keywords:
                terms.append(stripped)

            if match := re.match(r"^#{1,6}\s+(.+)", line):
                if HEADING_NUMBER.match(match[1]):
                    clean = line[:match.start(1)] + HEADING_NUMBER.sub("", match[1], count=1)
                    issues.append(Issue(*position, "手写的标题编号", match[1], f"把该标题行改为 `{clean}`。"))
                if line.startswith("# ") and ".unnumbered" not in match[1]:
                    chapters.append((re.sub(r"\s+\{[^{}]+}\s*$", "", match[1]).strip(), position))
            for match in _IMAGE.finditer(line):
                if locations is not None:
                    locations.images[match["alt"]].append(position)
                label = _LABEL.match(line, match.end())
                if label is None or not label[1].startswith("fig:"):
                    suggested = unused_label(f"fig:image-{path.name[:2]}-{number}", suggestions)
                    suggestions.add(suggested)
                    issues.append(Issue(*position, "没有标签的图", match[0],
                                        f"在图片链接后紧接 `{{#{suggested}}}`。已有属性块时在块首添加或替换为 `#{suggested}`，保留其他属性。"))
                elif bilingual and not _has_english(line[label.end():]):
                    issues.append(Issue(*position, "缺少英文题注", label[1], ENGLISH_CAPTION_FIX))
            if index > 1 and _TABLE_SEPARATOR.fullmatch(stripped) and lines[index - 2].lstrip().startswith("|"):
                caption_line, caption = next(((i, lines[i - 1].strip()) for i in range(index - 2, 0, -1)
                                              if lines[i - 1].strip()), (0, ""))
                label = _LABEL.search(caption) if caption.startswith(": ") else None
                if label is None or not label[1].startswith("tbl:"):
                    suggested = unused_label(f"tbl:table-{path.name[:2]}-{number - 1}", suggestions)
                    suggestions.add(suggested)
                    caption_position = (path.name, caption_line + offset if caption.startswith(": ") else number - 1)
                    fix = (f"在表题末尾加 `{{#{suggested}}}`。已有标签时替换标签，保留其他属性。" if caption.startswith(": ")
                           else f"在表头上方加 `: 表名 {{#{suggested}}}`，填写实际表名，表题与表头之间空一行。")
                    issues.append(Issue(*caption_position, "没有标签的表", lines[index - 2].strip(), fix))
                elif bilingual and not _has_english(caption[label.end():]):
                    issues.append(Issue(path.name, caption_line + offset, "缺少英文题注", label[1], ENGLISH_CAPTION_FIX))
            for group in _CITATIONS.findall(line):
                for key in _KEY.findall(group):
                    if key.startswith(("fig:", "tbl:", "eq:", "sec:")):
                        if locations is not None:
                            locations.references[key].append((path.name, number))
                        if key not in labels:
                            issues.append(Issue(path.name, number, "未定义的引用", key, reference_fix(key)))
                    elif key not in bib_keys:
                        issues.append(Issue(path.name, number, "bib 中不存在的 key", key,
                                            f"把 `@{key}` 改为 `refs.bib` 中对应文献的 key。缺条目时导入该文献的 BibTeX，并将 key 设为 `{key}`。"))
    if required := profile.get("required_chapters"):
        actual = [title for title, _ in chapters]
        generated_title = None
        if profile["bibliography"].get("numbered"):
            generated_title = profile["roles"]["bibliography_title"]["text"]
            actual.append(generated_title)
        first = chapters[0][1] if chapters else (paths[0].name, 1)
        chapter_positions = dict(chapters)
        for kind, detail in chapter_issues(required, actual):
            position = chapter_positions.get(detail, first) if kind == "多出一级章节" else first
            issues.append(Issue(*position, kind, detail, chapter_fix(kind, detail, required, generated_title)))
    return issues


def _has_english(text):
    match = _EN_CAPTION.search(text)
    return bool(match and match[1].strip())
