import re
from dataclasses import dataclass
from pathlib import Path
from tempfile import TemporaryDirectory

import yaml

from .templates import DIVISIONS, load_package, matter_blocks, template_path

HEADING_NUMBER = re.compile(
    r"^(?:第[零〇一二两三四五六七八九十百千\d]+[章节篇部]\s*"
    r"|\d+(?:[.．]\d+)*(?:[.．、)）]\s*|\s+)"
    r"|[一二三四五六七八九十]+[、.．]\s*|[（(]\d+[)）]\s*)"
)

_ABSTRACT = """<!-- 将中英文摘要和关键词填入各自的块内。关键词写法示例见《Markdown 写作规范》第 2 节。 -->
::: abstract
:::

::: keywords
:::

::: abstract-en
:::

::: keywords-en
:::
"""

_BIB_ENTRY = re.compile(r"(?im)^\s*@(?!comment\b|string\b|preamble\b)[a-z]+\s*[{(]\s*([^\s,]+)\s*,")


def bibliography_keys(folder):
    bib = folder / "refs.bib"
    return set(_BIB_ENTRY.findall(bib.read_text(encoding="utf-8-sig"))) if bib.is_file() else set()


def manuscript_files(folder: Path) -> list[Path]:
    return sorted(path for path in folder.glob("*.md") if re.fullmatch(r"\d{2}-.+\.md", path.name))


@dataclass
class Subdocument:
    path: Path
    content: str
    metadata: dict
    header_lines: int

    @property
    def title(self):
        return self.value("title") or self.path.stem.partition("-")[2]

    def value(self, key):
        value = self.metadata.get(key)
        return value.strip() if isinstance(value, str) else ""


def subdocuments(folder):
    parts = []
    for path in manuscript_files(folder):
        if path.name == "00-摘要.md":
            continue
        text = path.read_text(encoding="utf-8-sig")
        front = re.match(r"\A---[ \t]*\n(.*?)^---[ \t]*(?:\n|$)", text, re.MULTILINE | re.DOTALL)
        metadata = {}
        if front:
            try:
                metadata = yaml.safe_load(front[1])
            except yaml.YAMLError:
                pass
        parts.append(Subdocument(path, text[front.end():] if front else text,
                                 metadata if isinstance(metadata, dict) else {},
                                 front[0].count("\n") if front else 0))
    return parts


def create_manuscript(folder: Path, template: str) -> Path:
    profile = load_package(template_path(template))
    folder = folder.resolve()
    if folder.exists() and (not folder.is_dir() or any(folder.iterdir())):
        raise FileExistsError(f"文稿目录 {folder} 已有内容，请指定新目录或空目录。")

    metadata = yaml.safe_dump({"template": template}, allow_unicode=True)
    files = {
        "meta.yaml": metadata + (
            "title: '' # 题目，例如：跨项目排版试排\n"
            "title-en: '' # 英文题目\n"
            "author: '' # 作者姓名\n"
        ),
        "00-摘要.md": _ABSTRACT,
        "01-绪论.md": "# 绪论\n\n<!-- 另起一段写正文。二级标题示例：## 研究背景 -->\n",
        "99-致谢.md": "# 致谢 {.unnumbered}\n\n<!-- 在本标题下填写致谢正文。 -->\n",
        "refs.bib": "",
    }
    if defaults := profile.get("metadata_defaults"):
        files["meta.yaml"] = yaml.safe_dump(
            {"template": template, "title": "", "title-en": "", "author": "", **defaults},
            allow_unicode=True, sort_keys=False,
        )
    if "front_matter" in profile or "back_matter" in profile:
        names = {block["id"] for block in matter_blocks(profile)}
        for language in ("zh", "en"):
            if f"abstract_{language}" in names:
                names.add(f"keywords_{language}")
        if blocks := [block for name, block in DIVISIONS.items() if name in names]:
            files["00-摘要.md"] = "\n".join(f"::: {block}\n:::\n" for block in blocks)
        else:
            files.pop("00-摘要.md")
        if "acknowledgments" not in names:
            files.pop("99-致谢.md")
    if chapters := profile.get("required_chapters"):
        files.pop("01-绪论.md")
        for index, chapter in enumerate(chapters, 1):
            if not (profile["bibliography"].get("numbered") and chapter == profile["roles"]["bibliography_title"]["text"]):
                files[f"{index:02}-{chapter}.md"] = f"# {chapter}\n"
    if profile.get("subdocuments"):
        files.pop("01-绪论.md")
        files["01-译文.md"] = "---\ntitle: ''\nauthor-info: ''\nsource: ''\n---\n\n# 正文\n"
    folder.parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(prefix="md2word-new-", dir=folder.parent) as temporary:
        staging = Path(temporary) / "manuscript"
        (staging / "img").mkdir(parents=True)
        for filename, text in files.items():
            (staging / filename).write_text(text, encoding="utf-8", newline="\n")
        if folder.is_dir():
            folder.rmdir()
        staging.rename(folder)
    return folder
