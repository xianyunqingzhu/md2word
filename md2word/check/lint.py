import re
from dataclasses import dataclass
from pathlib import Path

import yaml

from ..manuscript import HEADING_NUMBER, manuscript_files
from ..templates import read_mapping, template_path

_LABEL = re.compile(r"\{#((?:fig|tbl|eq|sec):[A-Za-z][A-Za-z0-9-]*)(?=[\s}])")
_CITATIONS = re.compile(r"\[[^\[\]]*@[\w][^\[\]]*\]")
_KEY = re.compile(r"(?<![\w@])@([\w][\w:.+/-]*)")
_IMAGE = re.compile(r"!\[(?:\\.|[^\]\\])*\]\([^)]+\)")
_TABLE_SEPARATOR = re.compile(r"^\|(?:\s*:?-+:?\s*\|)+$")
_KEYWORDS = re.compile(r"^:::\s+(keywords(?:-en)?)\s*$")
_BIB_ENTRY = re.compile(r"(?im)^\s*@(?!comment\b|string\b|preamble\b)[a-z]+\s*[{(]\s*([^\s,]+)\s*,")


@dataclass(frozen=True)
class Issue:
    file: str
    line: int
    kind: str
    detail: str

    def __str__(self) -> str:
        return f"{self.file}:{self.line}  {self.kind}  {self.detail}"


def lint(folder: Path, *, abstract_rules=None) -> list[Issue]:
    if not folder.is_dir():
        raise FileNotFoundError(f"找不到文稿目录 {folder}。")
    paths = manuscript_files(folder)
    if not paths:
        raise ValueError(f"{folder} 中没有按两位序号命名的 Markdown 文稿。")

    if abstract_rules is None:
        meta = folder / "meta.yaml"
        metadata = yaml.safe_load(meta.read_text(encoding="utf-8-sig")) if meta.is_file() else {}
        name = (metadata or {}).get("template", "ecust-thesis")
        profile = template_path(name) / "profile.yaml"
        abstract_rules = read_mapping(profile)["abstract"]
    minimum, maximum = abstract_rules["keywords_min"], abstract_rules["keywords_max"]
    bib = folder / "refs.bib"
    bib_keys = set(_BIB_ENTRY.findall(bib.read_text(encoding="utf-8-sig"))) if bib.is_file() else set()
    texts = [(path, path.read_text(encoding="utf-8-sig")) for path in paths]
    labels = {label for _, text in texts for label in _LABEL.findall(text)}
    issues = []
    for path, text in texts:
        keywords = None
        terms = []
        lines = text.splitlines()
        for number, line in enumerate(lines, start=1):
            stripped = line.strip()
            if match := _KEYWORDS.fullmatch(stripped):
                keywords = (number, match[1])
                terms = []
            elif keywords and stripped == ":::":
                start, language = keywords
                separator = abstract_rules["keywords_en_separator" if language == "keywords-en"
                                           else "keywords_zh_separator"].strip()
                count = len([term for term in " ".join(terms).split(separator) if term.strip()])
                if not minimum <= count <= maximum:
                    issues.append(Issue(path.name, start, "关键词数量不符", f"{count} 个，应为 {minimum}–{maximum} 个"))
                keywords = None
            elif keywords:
                terms.append(stripped)

            if match := re.match(r"^#{1,6}\s+(.+)", line):
                if HEADING_NUMBER.match(match[1]):
                    issues.append(Issue(path.name, number, "手写的标题编号", match[1]))
            for match in _IMAGE.finditer(line):
                label = _LABEL.match(line, match.end())
                if label is None or not label[1].startswith("fig:"):
                    issues.append(Issue(path.name, number, "没有标签的图", match[0]))
            if number > 1 and _TABLE_SEPARATOR.fullmatch(stripped) and lines[number - 2].lstrip().startswith("|"):
                caption = next((earlier.strip() for earlier in reversed(lines[:number - 2]) if earlier.strip()), "")
                label = _LABEL.search(caption) if caption.startswith(": ") else None
                if label is None or not label[1].startswith("tbl:"):
                    issues.append(Issue(path.name, number - 1, "没有标签的表", lines[number - 2].strip()))
            for group in _CITATIONS.findall(line):
                for key in _KEY.findall(group):
                    if key.startswith(("fig:", "tbl:", "eq:", "sec:")):
                        if key not in labels:
                            issues.append(Issue(path.name, number, "未定义的引用", key))
                    elif key not in bib_keys:
                        issues.append(Issue(path.name, number, "bib 中不存在的 key", key))
    return issues
