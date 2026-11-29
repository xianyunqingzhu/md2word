import re

_TYPES = {
    "J": ("article", "journal"),
    "M": ("book", "publisher"),
    "D": ("thesis", "school"),
    "C": ("inproceedings", "booktitle"),
    "A": ("incollection", "booktitle"),
    "S": ("standard", "publisher"),
    "R": ("techreport", "institution"),
    "EB/OL": ("online", "url"),
    "N": ("article", "journal"),
}
_TYPE_MARK = re.compile(r"^(.+?)\s*\[([A-Z]+(?:/[A-Z]+)?)\]\s*[.。]?\s*(.*)$")
_TITLE_SPLIT = re.compile(r"[。．]\s*|\.\s+(?![A-Z]\.(?:\s|$))")
_YEAR = re.compile(r"(?<!\d)(?:18|19|20|21)\d{2}(?!\d)")
_URL = re.compile(r"https?://[^\s<>【】\[\]]+")
_BIB_ESCAPES = str.maketrans({"\\": r"\textbackslash{}", **{key: "\\" + key for key in "{}%&#_$"}})


def _authors(text: str) -> str:
    names = []
    for name in re.split(r"\s*[,，、]\s*", text):
        if match := re.fullmatch(r"(.+?)\s+((?:[A-Z]\.?\s*)+)", name):
            initials = " ".join(letter + "." for letter in re.findall(r"[A-Z]", match[2]))
            name = f"{match[1]}, {initials}"
        names.append(name)
    return " and ".join(names)


def _fields(original: str) -> tuple[str, dict[str, str]] | None:
    match = _TYPE_MARK.fullmatch(original)
    if not match or match[2] not in _TYPES:
        return None
    leading, code, details = match.groups()
    parts = _TITLE_SPLIT.split(leading, maxsplit=1)
    if len(parts) != 2 or not all(part.strip() for part in parts):
        return None

    author, title = (part.strip() for part in parts)
    entry_type, venue = _TYPES[code]
    identity = {"number": author} if code == "S" else {"author": _authors(author)}
    fields = {**identity, "title": title}
    url = _URL.search(details)
    dates = _YEAR.search(_URL.sub(lambda match: " " * len(match[0]), details))
    if dates:
        fields["year"] = dates[0]
    if url:
        fields["url"] = url[0].rstrip(".。;,，")
    if code == "EB/OL":
        if not url and not details:
            return None
        if not url:
            fields["note"] = details.rstrip(".。")
    elif not dates:
        return None
    else:
        place = details[:dates.start()].rstrip(" ,，.。")
        if code in {"M", "D", "S", "R", "C", "A"}:
            location = re.split(r"[:：]", place, maxsplit=1)
            if len(location) == 2 and not place.lower().startswith(("见:", "见：", "in:")):
                fields["address"], place = (item.strip() for item in location)
            if code == "A":
                place = re.sub(r"^(?:见|In)\s*[:：]\s*", "", place, flags=re.I)
                place = re.sub(r"\[[CM]\]\s*[.。]?", " ", place).strip()
        if place:
            fields[venue] = place
        remainder = details[dates.end():].strip(" ,，.。")
        if code in {"J", "N"} and (
            work := re.fullmatch(r"(\d+)?\s*(?:[（(]([^）)]+)[）)])?\s*(?:[:：]\s*(.+))?", remainder)
        ):
            for key, value in zip(("volume", "number", "pages"), work.groups()):
                if value:
                    fields[key] = value
        elif remainder and not url:
            fields["pages" if re.fullmatch(r"[\d–—-]+", remainder) else "note"] = remainder

    if re.search(r"[\u3400-\u9fff]", title):
        fields["language"] = "zh"
    return entry_type, fields


def render_bibliography(entries: dict[int, str]) -> tuple[str, list[tuple[int, str]]]:
    lines = []
    issues = []
    for number, original in entries.items():
        parsed = _fields(original)
        if parsed is None:
            issues.append((len(lines) + 1, f"文献 [{number}] 需人工核对，原文已存入 note。"))
            lines.append("% TODO 需人工核对")
            parsed = "misc", {"note": original}
        entry_type, fields = parsed
        lines.append(f"@{entry_type}{{ref{number},")
        lines.extend(f"  {key} = {{{value.translate(_BIB_ESCAPES)}}}," for key, value in fields.items() if value)
        lines.extend(["}", ""])
    return "\n".join(lines), issues
