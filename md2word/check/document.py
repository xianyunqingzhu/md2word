import re
from dataclasses import dataclass

from docx.enum.section import WD_SECTION_START
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

from ..fields import fields
from ..ooxml import element
from ..postprocess.equations import number_space_pt
from .formatting import Formatting, _attributes
from .report import Problem


PARAGRAPH_FIELDS = {
    "alignment": "对齐", "space_before_pt": "段前间距（磅）", "space_after_pt": "段后间距（磅）",
    "line_spacing": "行距倍数", "page_break_before": "段前分页", "keep_with_next": "与下段同页",
    "keep_lines": "段中不分页", "outline_level": "大纲级别",
}
RUN_FIELDS = {
    "font_east_asia": "中文字体", "font_latin": "西文字体", "font_hansi": "西文字体（hAnsi）",
    "size_pt": "字号（磅）", "bold": "加粗", "color": "颜色", "character_spacing_pt": "字间距（磅）",
    "underline": "下划线", "vertical_align": "上标位置",
}


@dataclass
class ParagraphInfo:
    paragraph: Paragraph
    role: str | None
    section: int
    where: str
    text: str


class Manuscript:
    def __init__(self, document, profile, report, manifest):
        self.document = document
        self.profile = profile
        self.roles = profile["roles"]
        self.report = report
        self.format = Formatting(document)
        self.style_roles = {
            name.casefold(): key for key, role in self.roles.items()
            for name in (role["style"], *role.get("aliases", ()))
        }
        self.targets = {entry["bookmark"]: entry for entry in (manifest or {}).get("labels", {}).values()}
        self.paragraphs = self._paragraphs()

    def _paragraphs(self):
        result = []
        section, index = 1, 0
        active = {}
        for node in self.document._element.body.iter(qn("w:p"), qn("w:bookmarkStart"), qn("w:bookmarkEnd")):
            if node.tag == qn("w:bookmarkStart"):
                if target := self.targets.get(node.get(qn("w:name"))):
                    active[node.get(qn("w:id"))] = target
                continue
            if node.tag == qn("w:bookmarkEnd"):
                active.pop(node.get(qn("w:id")), None)
                continue
            index += 1
            p = Paragraph(node, self.document._body)
            name = self.format.paragraph_style(node)
            text = p.text.strip()
            if text or node.xpath(".//w:drawing | ./m:oMath | ./m:oMathPara"):
                role = self.style_roles.get((name or "").casefold())
                where = f"第 {section} 节第 {index} 段「{(text or name or '图像')[:20]}」"
                expected = self._role_at(node, active)
                if expected and role != expected:
                    self.report.check(where, "段落样式", name, self.roles[expected]["style"])
                    role = expected
                result.append(ParagraphInfo(p, role, section, where, text))
            if node.xpath("w:pPr/w:sectPr"):
                section += 1
                index = 0
        return result

    def _role_at(self, node, active):
        if next(node.iterancestors(qn("w:tc")), None) is not None:
            return "table_body"
        # Word 可把表格或题注书签的结束标记移到下一段文字之前。
        at_content = active.copy()
        for child in node.iter(qn("w:bookmarkStart"), qn("w:bookmarkEnd"), qn("w:t"),
                               qn("w:drawing"), qn("m:oMath"), qn("m:oMathPara")):
            if child.tag == qn("w:bookmarkEnd"):
                at_content.pop(child.get(qn("w:id")), None)
            elif child.tag == qn("w:bookmarkStart"):
                if target := self.targets.get(child.get(qn("w:name"))):
                    at_content[child.get(qn("w:id"))] = target
            else:
                break
        for entry in reversed(at_content.values()):
            kind = entry["type"]
            if kind == "figure":
                return "figure" if node.xpath(".//w:drawing") else "figure_caption"
            if kind == "table":
                return "table_caption"
            if kind == "equation":
                return "equation"
            if entry.get("role"):
                return entry["role"]
        return None

    @property
    def body_headings(self):
        return [info for info in self.paragraphs if info.role and self.roles[info.role].get("outline_level")]

    def width(self, index):
        section = self.document.sections[min(index - 1, len(self.document.sections) - 1)]
        return section.page_width.twips - section.left_margin.twips - section.right_margin.twips

    def paragraphs_and_runs(self):
        table_rows = {
            row._tr: i < len(table.rows) - 1 and not self.profile["table"]["allow_split"]
            for table in self.document.tables for i, row in enumerate(table.rows)
        }
        for info in self.paragraphs:
            role = info.role
            node = info.paragraph._p
            if role is None:
                self.report.check(info.where, "未知段落", self.format.paragraph_style(node), "profile 中定义的段落样式")
                continue
            expected = self.roles[role]
            if role == "table_body":
                row = next(node.iterancestors(qn("w:tr")), None)
                if row in table_rows:
                    expected = {**expected, "keep_with_next": table_rows[row]}
            self.paragraph(info, expected)
            if role == "equation":
                self.equation(info)

    def paragraph(self, info, role):
        node = info.paragraph._p
        actual = self.format.paragraph(node)
        check = self.report.check
        for key, label in PARAGRAPH_FIELDS.items():
            if key in role:
                tolerance = 0.5 if key in ("space_before_pt", "space_after_pt") else None
                check(info.where, label, actual.get(key), role[key], tolerance)
        points = role.get("size_pt", self.profile["defaults"]["run"]["size_pt"])
        if "first_line_chars" in role:
            chars = actual["first_line_chars"]
            if chars is None:
                check(info.where, "首行缩进（磅）", actual["first_line_pt"] or 0, role["first_line_chars"] * points, 0.5)
            else:
                check(info.where, "首行缩进（字符）", chars, role["first_line_chars"])
        for side, label in (("left", "左"), ("right", "右")):
            chars = actual[f"{side}_indent_chars"]
            distance = actual[f"{side}_indent_pt"]
            if f"{side}_indent_chars" in role and chars is not None:
                check(info.where, f"{label}缩进（字符）", chars, role[f"{side}_indent_chars"])
            elif f"{side}_indent_pt" in role:
                expected = role.get(f"{side}_indent_chars", 0) * points + role[f"{side}_indent_pt"]
                value = chars * points if chars is not None else distance
                if side == "right" and info.role == "equation" and info.text and abs(value - expected) > 0.5:
                    expected += number_space_pt(info.text, self.roles["equation_number"]["size_pt"])
                check(info.where, f"{label}缩进（磅）", value, expected, 0.5)
        if "right_tab" in role:
            width = self.width(info.section)
            bounds = [position for position, leader in actual["right_tabs"].items() if leader == role["right_tab"]]
            closest = min(bounds, default=None, key=lambda position: abs(position - width))
            check(info.where, "右对齐制表位（磅）", closest / 20 if closest is not None else "缺失", width / 20, 0.5)
        if "bottom_border" in role:
            border = actual["bottom_border"] or {}
            target = role["bottom_border"]
            check(info.where, "页眉下边框", border.get("val"), target["style"])
            check(info.where, "页眉下边框线宽（磅）", int(border.get("sz", 0)) / 8, target["width_pt"])
            check(info.where, "页眉下边框距离（磅）", int(border.get("space", 0)), target["space_pt"], 0.5)

        self.run(info, element("r"), role, "样式")
        for run in node.iter(qn("w:r")):
            text = "".join(run.xpath("w:t/text()")).strip()
            if not text:
                continue
            style = self.format.run_style(run)
            key = self.style_roles.get((style or "").casefold())
            inline = self.roles.get(key, {})
            if key == "hyperlink" and (info.role or "").startswith("toc_"):
                inline = {}
            if inline and inline.get("type") == "character":
                expected = {**role, **inline}
            else:
                expected = role
            self.run(info, run, expected, text)

    def run(self, info, run, role, text):
        actual = self.format.run(info.paragraph._p, run, toc=(info.role or "").startswith("toc_"))
        expected = dict(role)
        expected["font_hansi"] = role.get("font_latin")
        # 正文的直接加粗可来自 Markdown 的强调，段落样式的粗细仍单独检查。
        if info.role in ("body", "abstract_body") and role is self.roles[info.role] and text != "样式":
            expected.pop("bold", None)
        for key, label in RUN_FIELDS.items():
            if expected.get(key) is not None:
                where = info.where if text == "样式" else f"{info.where} /「{text[:20]}」"
                tolerance = 0.1 if key == "size_pt" else 0.5 if key == "character_spacing_pt" else None
                self.report.check(where, label, actual.get(key), expected[key], tolerance)

    def equation(self, info):
        p = info.paragraph._p
        math = p.xpath("./m:oMath | ./m:oMathPara/m:oMath")
        self.report.check(info.where, "原生公式", bool(math), True)
        if p.xpath("./m:oMathPara"):
            alignment = p.xpath("./m:oMathPara/m:oMathParaPr/m:jc/@m:val")
            default = self.document.settings.element.xpath("m:mathPr/m:defJc/@m:val")
            self.report.check(info.where, "独立公式对齐", (alignment or default or ["centerGroup"])[0],
                              self.roles["equation"]["alignment"])
        expected = self.roles["equation"]["size_pt"]
        for run in p.iter(qn("m:r")):
            self.report.check(info.where, "原生公式字号（磅）", self.format.run(p, run)["size_pt"], expected, 0.1)
        if info.text:
            self.report.check(info.where, "公式编号前制表符", bool(p.xpath("w:r/w:tab")), True)
            styled = any(self.style_roles.get((self.format.run_style(run) or "").casefold()) == "equation_number"
                         for run in p.iter(qn("w:r")))
            self.report.check(info.where, "公式编号样式", styled, True)

    def sections(self, updated, title):
        rules = [rule for rule in self.profile["sections"] if rule["new_section"]]
        sections = self.document.sections
        check = self.report.check
        check("全文", "分节数量", len(sections), len(rules))
        for i, (section, rule) in enumerate(zip(sections, rules), 1):
            where = f"第 {i} 节（{rule['id']}）"
            bindings = ("page_width", "page_height", "top_margin", "bottom_margin",
                        "left_margin", "right_margin", "header_distance", "footer_distance")
            keys = ("width_cm", "height_cm", "top_cm", "bottom_cm", "left_cm", "right_cm", "header_cm", "footer_cm")
            labels = ("纸张宽", "纸张高", "上边距", "下边距", "左边距", "右边距", "页眉距", "页脚距")
            for attr, key, label in zip(bindings, keys, labels, strict=True):
                value = getattr(section, attr)
                check(where, f"{label}（厘米）", round(value.cm, 3) if value is not None else None,
                      self.profile["page"][key], 0.02)
            style = WD_SECTION_START.NEW_PAGE if rule["new_page"] else WD_SECTION_START.CONTINUOUS
            check(where, "分节符类型", section.start_type.name, style.name)
            check(where, "首页页眉页脚不同", section.different_first_page_header_footer, False)
            numbering = _attributes(section._sectPr, "pgNumType")
            check(where, "页码格式", numbering.get("fmt", "decimal"), rule["page_format"])
            check(where, "页码起始值", int(numbering["start"]) if "start" in numbering else None, rule["page_start"])
            if role := rule.get("title_role"):
                first = next((item for item in self.paragraphs if item.section == i), None)
                check(where, "首段标题", first.role if first else None, role)
            for name, part in (("header", section.header), ("footer", section.footer)):
                self._page_story(i, name, part, rule, title, updated)

    def _page_story(self, index, name, part, rule, title, updated):
        label = "页眉" if name == "header" else "页脚"
        where = f"第 {index} 节{label}"
        check = self.report.check
        check(where, "链接上一节", part.is_linked_to_previous, False)
        # 避免检查时通过 python-docx 为没有引用的页眉页脚创建部件。
        if part.is_linked_to_previous:
            return
        codes = [code for _, code in fields(part._element)]
        anchors_page = rule["page_location"].startswith(name)
        check(where, "PAGE 域数量", sum(code.split()[:1] == ["PAGE"] for code in codes), int(anchors_page))
        actual = "\n".join(p.text for p in part.paragraphs).strip()
        if name == "header":
            expected = title if rule["header_left"] == "meta.title" else rule["header_left"]
            text, _, _ = actual.partition("\t") if anchors_page else (actual, "", "")
            if expected:
                check(where, "页眉左端题目", text, expected)
            if anchors_page:
                check(where, "页码前右制表符", any(p._p.xpath("w:r/w:tab") for p in part.paragraphs), True)
        elif not anchors_page:
            check(where, "页脚内容", actual, "")
        if updated and anchors_page:
            cached = actual.rsplit("\t", 1)[-1] if name == "header" else actual
            check(where, "PAGE 域保存结果", bool(cached.strip()) and not (name == "header" and cached == actual), True)
        for paragraph in part.paragraphs:
            if paragraph.text.strip():
                self.paragraph(ParagraphInfo(paragraph, name, index, where, paragraph.text), self.roles[name])

    def toc(self, updated):
        data = list(fields(self.document._element.body))
        toc_codes = [code for _, code in data if code.split()[:1] == ["TOC"]]
        check = self.report.check
        check("目录", "目录域数量", len(toc_codes), 1)
        levels = self.profile["toc"]["outline_levels"]
        if toc_codes:
            check("目录", "目录域级别范围", f'\\o "{min(levels)}-{max(levels)}"' in toc_codes[0], True)
        entries = [item for item in self.paragraphs if item.role in {f"toc_{n}" for n in levels}]
        if updated:
            expected = [(item.text, self.roles[item.role]["outline_level"]) for item in self.body_headings
                        if self.roles[item.role]["outline_level"] in levels]
            rows = [(item.text.rpartition("\t")[0], int(item.role[-1])) for item in entries]
            check("目录", "目录条目数量", len(rows), len(expected))
            for i, (actual, target) in enumerate(zip(rows, expected), 1):
                check(f"目录第 {i} 项", "目录标题及级别", actual, target)
        return entries

    def content(self, *, source_checked):
        rules = self.profile["abstract"]
        abstract = [info for info in self.paragraphs if info.role == "abstract_body" and info.section == 1]
        if abstract:
            count = len(re.findall(r"[\u3400-\u9fff]|[A-Za-z0-9]+", " ".join(info.text for info in abstract)))
            if count > rules["zh_max_chars"]:
                self.report.content.append(Problem(abstract[0].where, "摘要字数超限", f"{count} 字",
                                                   f"不超过 {rules['zh_max_chars']} 字"))
        if source_checked:
            return
        for info in self.paragraphs:
            if info.role == "keywords":
                language = "en" if info.section == 2 else "zh"
                label = self.roles[f"keywords_label_{language}"]["text"]
                separator = rules[f"keywords_{language}_separator"].strip()
                words = info.text.removeprefix(label).split(separator)
                count = sum(bool(word.strip()) for word in words)
                if not rules["keywords_min"] <= count <= rules["keywords_max"]:
                    self.report.content.append(Problem(info.where, "关键词数量不符", count,
                                                       f"{rules['keywords_min']}–{rules['keywords_max']} 个"))
