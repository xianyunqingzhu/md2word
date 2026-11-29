import re
from pathlib import Path
from tempfile import TemporaryDirectory

import yaml

from .templates import load_package, template_path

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


def manuscript_files(folder: Path) -> list[Path]:
    return sorted(path for path in folder.glob("*.md") if re.fullmatch(r"\d{2}-.+\.md", path.name))


def create_manuscript(folder: Path, template: str) -> Path:
    load_package(template_path(template))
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
    folder.parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(prefix="md2word-new-", dir=folder.parent) as temporary:
        staging = Path(temporary) / "manuscript"
        (staging / "img").mkdir(parents=True)
        for filename, text in files.items():
            (staging / filename).write_text(text, encoding="utf-8")
        if folder.is_dir():
            folder.rmdir()
        staging.rename(folder)
    return folder
