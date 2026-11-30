import re
from dataclasses import dataclass
from pathlib import Path

import yaml

from ..manuscript import HEADING_NUMBER, bibliography_keys, manuscript_files, subdocuments
from ..templates import read_mapping, template_path

_LABEL = re.compile(r"\{#((?:fig|tbl|eq|sec):[A-Za-z][A-Za-z0-9-]*)(?=[\s}])")
_CITATIONS = re.compile(r"\[[^\[\]]*@[\w][^\[\]]*\]")
_KEY = re.compile(r"(?<![\w@])@([\w][\w:.+/-]*)")
_IMAGE = re.compile(r"!\[(?:\\.|[^\]\\])*\]\([^)]+\)")
_TABLE_SEPARATOR = re.compile(r"^\|(?:\s*:?-+:?\s*\|)+$")
_KEYWORDS = re.compile(r"^:::\s+(keywords(?:-en)?)\s*$")
_EN_CAPTION = re.compile(r'\ben\s*=\s*"((?:\\.|[^"\\])*)"')


@dataclass(frozen=True)
class Issue:
    file: str
    line: int
    kind: str
    detail: str

    def __str__(self) -> str:
        return f"{self.file}:{self.line}  {self.kind}  {self.detail}"


def chapter_issues(expected, actual):
    missing = [chapter for chapter in expected if chapter not in actual]
    extra = [chapter for chapter in dict.fromkeys(actual) if chapter not in expected]
    for chapter in missing:
        yield "缺少必需章节", chapter
    for chapter in extra:
        yield "多出一级章节", chapter
    if not missing and not extra and actual != expected:
        yield "章节顺序不符", " → ".join(actual)


def lint(folder: Path, *, profile=None, parts=None) -> list[Issue]:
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
                    issues.append(Issue(part.path.name, 1, "译文缺少 front matter 字段", key))
            if (source := part.value("source")) and source not in bib_keys:
                issues.append(Issue(part.path.name, 1, "译文 source 不在 refs.bib", source))
    else:
        texts = [(path, path.read_text(encoding="utf-8-sig"), 0) for path in paths]
    labels = {label for _, text, _ in texts for label in _LABEL.findall(text)}
    chapters = []
    for path, text, offset in texts:
        keywords = None
        terms = []
        lines = text.splitlines()
        for index, line in enumerate(lines, start=1):
            number = index + offset
            stripped = line.strip()
            if check_keywords and (match := _KEYWORDS.fullmatch(stripped)):
                keywords = (number, match[1])
                terms = []
            elif keywords and stripped == ":::":
                start, language = keywords
                separator = abstract_rules["keywords_en_separator" if language == "keywords-en"
                                           else "keywords_zh_separator"].strip()
                count = len([term for term in " ".join(terms).split(separator) if term.strip()])
                minimum, maximum = abstract_rules["keywords_min"], abstract_rules["keywords_max"]
                if not minimum <= count <= maximum:
                    issues.append(Issue(path.name, start, "关键词数量不符", f"{count} 个，应为 {minimum}–{maximum} 个"))
                keywords = None
            elif keywords:
                terms.append(stripped)

            if match := re.match(r"^#{1,6}\s+(.+)", line):
                if HEADING_NUMBER.match(match[1]):
                    issues.append(Issue(path.name, number, "手写的标题编号", match[1]))
                if line.startswith("# ") and ".unnumbered" not in match[1]:
                    chapters.append(re.sub(r"\s+\{[^{}]+}\s*$", "", match[1]).strip())
            for match in _IMAGE.finditer(line):
                label = _LABEL.match(line, match.end())
                if label is None or not label[1].startswith("fig:"):
                    issues.append(Issue(path.name, number, "没有标签的图", match[0]))
                elif bilingual and not _has_english(line[label.end():]):
                    issues.append(Issue(path.name, number, "缺少英文题注", label[1]))
            if index > 1 and _TABLE_SEPARATOR.fullmatch(stripped) and lines[index - 2].lstrip().startswith("|"):
                caption = next((earlier.strip() for earlier in reversed(lines[:index - 2]) if earlier.strip()), "")
                label = _LABEL.search(caption) if caption.startswith(": ") else None
                if label is None or not label[1].startswith("tbl:"):
                    issues.append(Issue(path.name, number - 1, "没有标签的表", lines[index - 2].strip()))
                elif bilingual and not _has_english(caption[label.end():]):
                    issues.append(Issue(path.name, number - 1, "缺少英文题注", label[1]))
            for group in _CITATIONS.findall(line):
                for key in _KEY.findall(group):
                    if key.startswith(("fig:", "tbl:", "eq:", "sec:")):
                        if key not in labels:
                            issues.append(Issue(path.name, number, "未定义的引用", key))
                    elif key not in bib_keys:
                        issues.append(Issue(path.name, number, "bib 中不存在的 key", key))
    if required := profile.get("required_chapters"):
        if profile["bibliography"].get("numbered"):
            chapters.append(profile["roles"]["bibliography_title"]["text"])
        issues.extend(Issue("meta.yaml", 1, kind, detail) for kind, detail in chapter_issues(required, chapters))
    return issues


def _has_english(text):
    match = _EN_CAPTION.search(text)
    return bool(match and match[1].strip())
