import os
import shutil
import subprocess
from pathlib import Path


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
