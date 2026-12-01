"""收集命令耗时，不影响原命令的结果和退出码。"""

import json
import sys
from contextlib import contextmanager
from contextvars import ContextVar
from pathlib import Path
from tempfile import TemporaryDirectory
from time import perf_counter


TIMING_FILE = "耗时.json"
_active = ContextVar("md2word_timing", default=None)


class Timing:
    def __init__(self, command):
        self.command = command
        self.total_seconds = None
        self.steps = []
        self.stack = []
        self.combined = {}
        self.size = dict.fromkeys(("段落数", "图片数", "表格数", "公式数", "参考文献数", "PDF 页数"))
        self.warnings = []

    def warn(self, message):
        if message not in self.warnings:
            self.warnings.append(message)
            try:
                print(f"计时警告：{message}", file=sys.stderr)
            except Exception:
                # 终端输出不可用时仍保留 JSON 中的警告。
                pass

    def now(self):
        try:
            return perf_counter()
        except Exception as error:
            self.warn(f"无法读取计时器（{error}）")
            return None

    def percent(self, seconds):
        return seconds / self.total_seconds * 100 if self.total_seconds and seconds is not None else None

    def table(self):
        rows = ["| 步骤 | 耗时（秒） | 占总耗时 |", "| --- | ---: | ---: |"]
        for item in [*self.steps, {"name": "整条命令总耗时", "depth": 0, "seconds": self.total_seconds}]:
            name = "　" * item["depth"] + item["name"]
            if detail := item.get("detail"):
                name += f"（{detail}）"
            seconds = item["seconds"]
            percent = self.percent(seconds)
            elapsed = f"{seconds:.2f}" if seconds is not None else "—"
            share = f"{percent:.2f}%" if percent is not None else "—"
            rows.append(f"| {name} | {elapsed} | {share} |")
        return "\n".join(rows)

    def write(self, path):
        try:
            payload = {
                "command": self.command, "total_seconds": self.total_seconds, "size": self.size,
                "steps": [{**item, "percent_of_total": self.percent(item["seconds"])} for item in self.steps],
                "warnings": self.warnings,
            }
            with TemporaryDirectory(prefix="md2word-timing-", dir=path.parent) as temporary:
                staged = Path(temporary) / path.name
                staged.write_text(json.dumps(payload, ensure_ascii=False, indent=2) + "\n",
                                  encoding="utf-8", newline="\n")
                staged.replace(path)
        except Exception as error:
            self.warn(f"写入 {path.name} 失败（{error}）")

    def show(self):
        try:
            print(self.table())
        except Exception as error:
            self.warn(f"显示耗时表失败（{error}）")


@contextmanager
def collect(command):
    timing = Timing(command)
    token = _active.set(timing)
    started = timing.now()
    try:
        yield timing
    finally:
        try:
            ended = timing.now()
            if started is not None and ended is not None:
                timing.total_seconds = ended - started
        except Exception as error:
            timing.warn(f"计算总耗时失败（{error}）")
        finally:
            _active.reset(token)


@contextmanager
def step(name, *, detail=None, combine=False):
    """同一父步骤下的反复调用可累计到首次出现的那一行。"""
    timing = _active.get()
    if timing is None:
        yield
        return

    try:
        parent = timing.stack[-1] if timing.stack else None
        key = (parent, name)
        index = timing.combined.get(key) if combine else None
        if index is None:
            index = len(timing.steps)
            item = {"name": name, "depth": len(timing.stack), "seconds": None}
            if detail is not None:
                item["detail"] = detail
            timing.steps.append(item)
            if combine:
                timing.combined[key] = index
        started = timing.now()
        timing.stack.append(index)
    except Exception as error:
        timing.warn(f"启动步骤计时失败（{name}，{error}）")
        yield
        return
    try:
        yield
    finally:
        try:
            ended = timing.now()
            timing.stack.pop()
            if started is not None and ended is not None:
                item = timing.steps[index]
                item["seconds"] = (item["seconds"] or 0) + (ended - started)
        except Exception as error:
            timing.warn(f"计算步骤耗时失败（{name}，{error}）")


def include_worker(path):
    timing = _active.get()
    if timing is None:
        return
    try:
        payload = json.loads(path.read_text(encoding="utf-8"))
        offset = len(timing.stack)
        timing.steps.extend([{**item, "depth": item["depth"] + offset} for item in payload["steps"]])
        for message in payload["warnings"]:
            timing.warn(message)
    except Exception as error:
        timing.warn(f"读取 Word 子进程的耗时失败（{error}）")


def record_size(read):
    timing = _active.get()
    if timing is not None:
        try:
            timing.size.update(read())
        except Exception as error:
            timing.warn(f"记录文档规模失败（{error}）")
