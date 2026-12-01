from dataclasses import dataclass, field


def _cell(value):
    return str(value).replace("|", "\\|").replace("\n", " ").replace("\r", "").replace("\t", " ⇥ ")


@dataclass(frozen=True)
class Problem:
    location: str
    item: str
    actual: object
    expected: object


@dataclass(frozen=True)
class Issue:
    file: str
    line: int
    kind: str
    detail: str
    fix: str

    def markdown(self) -> str:
        problem = f"{self.kind}（{self.detail}）" if self.detail else self.kind
        return "- [ ] " + " | ".join(map(_cell, (f"{self.file}:{self.line}", problem, self.fix)))


def content_section(issues):
    return ["## 内容问题", "", *([issue.markdown() for issue in issues] or ["无。"])]


@dataclass
class Report:
    passed: int = 0
    tools: list[Problem] = field(default_factory=list)
    content: list[Issue] = field(default_factory=list)
    statistics: dict[str, int | str] = field(default_factory=dict)
    unverified: list[str] = field(default_factory=list)
    fallback_file: str = "文稿.docx"
    document_name: str = ""

    @property
    def exit_code(self):
        return 1 if self.tools else 2 if self.content else 0

    def check(self, location, item, actual, expected, tolerance=None):
        if tolerance is not None and type(actual) in (int, float) and type(expected) in (int, float):
            passed = abs(actual - expected) <= tolerance + 1e-9
        else:
            passed = actual == expected
        if passed:
            self.passed += 1
        else:
            problem = Problem(location, item, actual, expected)
            if problem not in self.tools:
                self.tools.append(problem)
        return passed

    def add_content(self, position, kind, detail, fix, *, context=""):
        if position is None:
            position = (self.fallback_file, 0)
            if context:
                detail = f"{detail}，{context}" if detail else context
        self.content.append(Issue(*position, kind, detail, fix))

    def markdown(self):
        lines = [
            f"通过项 {self.passed} | 工具问题 {len(self.tools)} 项 | 内容问题 {len(self.content)} 项", "",
            *content_section(self.content), "", "## 工具问题", "",
        ]
        if self.tools:
            lines.extend(["| 位置 | 检查项 | 实际值 | 应为值 |", "| --- | --- | --- | --- |"])
            for p in self.tools:
                lines.append("| " + " | ".join(map(_cell, (p.location, p.item, p.actual, p.expected))) + " |")
        else:
            lines.append("无。")
        lines.extend(["", "## 未能自动验证", ""])
        lines.extend(f"- {item}" for item in self.unverified)
        lines.append("- WPS 实际显示和公式编辑请按《人工验收清单》核对。")
        lines.extend(["", "## 统计", ""])
        lines.extend(f"- {key} {value}" for key, value in self.statistics.items())
        return "\n".join(lines) + "\n"
