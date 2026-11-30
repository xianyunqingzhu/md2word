import os
import shutil
import subprocess
from pathlib import Path


def plain_text(value):
    if isinstance(value, list):
        return "".join(plain_text(item) for item in value)
    if not isinstance(value, dict):
        return ""
    kind = value["t"]
    if kind in {"Space", "SoftBreak", "LineBreak"}:
        return " "
    content = value.get("c")
    if kind == "Str":
        return content
    if kind in {"Math", "Code"}:
        return content[1]
    if kind in {"Image", "Link", "Span", "Cite"}:
        return plain_text(content[1])
    if kind == "Note":
        return ""
    return plain_text(content)


def run_pandoc(*args: str | Path, cwd: Path | None = None, source: str | None = None) -> str:
    executable = shutil.which("pandoc")
    # winget 安装到用户目录后，已经启动的终端可能还没读到新的 PATH。
    if executable is None and os.name == "nt" and (local_app_data := os.getenv("LOCALAPPDATA")):
        installed = Path(local_app_data) / "Pandoc" / "pandoc.exe"
        if installed.is_file():
            executable = str(installed)
    if executable is None:
        raise FileNotFoundError("找不到 Pandoc。请安装项目 README 中记录的版本。")

    result = subprocess.run(
        [executable, *(str(arg) for arg in args)],
        cwd=cwd,
        input=source,
        capture_output=True,
        encoding="utf-8",
        errors="replace",
    )
    if result.returncode:
        raise ValueError(f"Pandoc 转换出错（退出码 {result.returncode}）\n{result.stderr.strip()}")
    return result.stdout
