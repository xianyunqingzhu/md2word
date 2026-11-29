from dataclasses import dataclass, field


def _cell(value):
    return str(value).replace("|", "\\|").replace("\n", " ").replace("\r", "").replace("\t", " ⇥ ")


@dataclass(frozen=True)
class Problem:
    location: str
    item: str
    actual: object
    expected: object


@dataclass
class Report:
    passed: int = 0
    tools: list[Problem] = field(default_factory=list)
    content: list[Problem] = field(default_factory=list)
    statistics: dict[str, int | str] = field(default_factory=dict)
    unverified: list[str] = field(default_factory=list)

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

    def markdown(self):
        lines = [
            "# 检查报告", "", "## 总结", "",
            f"- 通过项 {self.passed}", f"- 工具问题 {len(self.tools)} 项", f"- 内容问题 {len(self.content)} 项",
        ]
        for title, problems in (("工具问题", self.tools), ("内容问题", self.content)):
            lines.extend(["", f"## {title}", ""])
            if problems:
                lines.extend(["| 位置 | 检查项 | 实际值 | 应为值 |", "| --- | --- | --- | --- |"])
                for p in problems:
                    lines.append("| " + " | ".join(map(_cell, (p.location, p.item, p.actual, p.expected))) + " |")
            else:
                lines.append("无。")
        lines.extend(["", "## 统计", ""])
        lines.extend(f"- {key} {value}" for key, value in self.statistics.items())
        lines.extend(["", "## 未能自动验证", ""])
        lines.extend(f"- {item}" for item in self.unverified)
        lines.append("- WPS 实际显示和公式编辑请按《人工验收清单》核对。")
        return "\n".join(lines) + "\n"
