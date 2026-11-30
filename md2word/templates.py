from collections.abc import Iterator
from pathlib import Path

import yaml


TEMPLATES_DIR = Path(__file__).resolve().parent.parent / "templates"
DIVISIONS = {"abstract_zh": "abstract", "abstract_en": "abstract-en",
             "keywords_zh": "keywords", "keywords_en": "keywords-en"}


def read_mapping(path: Path) -> dict:
    try:
        value = yaml.safe_load(path.read_text(encoding="utf-8-sig"))
    except yaml.YAMLError as error:
        raise ValueError(f"无法读取配置 {path}。{error}") from error
    if not isinstance(value, dict):
        raise ValueError(f"{path} 需要包含键值配置。")
    return value


def template_path(name: object) -> Path:
    if not isinstance(name, str) or not name or Path(name).name != name or name in (".", ".."):
        raise ValueError("请填写模板包名，例如 华理毕业论文。")
    folder = TEMPLATES_DIR / name
    if not (folder / "profile.yaml").is_file():
        raise FileNotFoundError(f"找不到模板包 {name}。可用模板见 md2word templates。")
    return folder


def load_package(folder: Path) -> dict:
    profile = read_mapping(folder / "profile.yaml")
    bibliography = profile.get("bibliography")
    csl = bibliography.get("csl") if isinstance(bibliography, dict) else None
    if not isinstance(csl, str) or not csl.strip():
        raise ValueError(f"模板包 {folder.name} 的 profile.yaml 需要填写 bibliography.csl。")
    for asset in (folder / "reference.docx", folder / csl):
        if not asset.is_file():
            raise FileNotFoundError(f"模板包 {folder.name} 缺少 {asset.name}。")
    return profile


def available_packages() -> Iterator[tuple[str, str]]:
    for folder in sorted(TEMPLATES_DIR.iterdir()):
        if not (folder / "profile.yaml").is_file():
            continue
        try:
            profile = load_package(folder)
        except (OSError, ValueError):
            continue
        description = profile.get("description")
        description = description.strip() if isinstance(description, str) else ""
        yield folder.name, description or "暂无说明"


def matter_blocks(profile):
    sections = {rule["id"]: rule for rule in profile["sections"]}
    if "front_matter" in profile or "back_matter" in profile:
        items = [*profile.get("front_matter", ()), *profile.get("back_matter", ())]
        if all((item if isinstance(item, str) else item["id"]) != "body" for item in items):
            items.insert(len(profile.get("front_matter", ())), "body")
    else:
        items = list(sections)
    for item in items:
        block = {"id": item} if isinstance(item, str) else item
        yield {**sections.get(block["id"], {}), **block}


def section_rules(profile, subdocuments=0):
    for block in matter_blocks(profile):
        if block.get("new_section"):
            if block["id"] == "body" and profile.get("subdocuments"):
                for index in range(subdocuments):
                    yield {**block, "part": index, "page_start": None if index else block["page_start"],
                           "title_role": profile["subdocuments"]["title_role"]}
            else:
                yield block


def division_role(profile, name):
    return next((block["role"] for block in matter_blocks(profile)
                 if block["id"] == name and "role" in block),
                "abstract_body" if name.startswith("abstract") else "keywords")
