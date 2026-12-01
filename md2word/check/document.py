import re
from dataclasses import dataclass

from docx.enum.section import WD_SECTION_START
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

from ..fields import fields
from ..ooxml import element
from ..postprocess.equations import number_space_pt
from ..postprocess.structure import header_text, meta_lines
from ..templates import division_role, matter_blocks, section_rules
from ..timing import step
from .formatting import Formatting, _attributes
from .lint import SourceLocations, chapter_fix, chapter_issues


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
    def __init__(self, document, profile, report, manifest, *, locations=None):
        self.document = document
        self.profile = profile
        self.roles = profile["roles"]
        self.report = report
        self.locations = locations if locations is not None else SourceLocations()
        self.format = Formatting(document)
        self.style_roles = {
            name.casefold(): key for key, role in self.roles.items()
            for name in (role["style"], *role.get("aliases", ()))
        }
        self.targets = {entry["bookmark"]: entry for entry in (manifest or {}).get("labels", {}).values()}
        self.parts = (manifest or {}).get("subdocuments")
        self.blocks = list(matter_blocks(profile))
        self.has_toc = any(b["id"] == "toc" for b in self.blocks)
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
                if entry.get("caption_en") and Paragraph(node, self.document._body).text.strip() == entry["caption_en"]:
                    return "figure_caption_en"
                return "figure" if node.xpath(".//w:drawing") else "figure_caption"
            if kind == "table":
                if entry.get("caption_en") and Paragraph(node, self.document._body).text.strip() == entry["caption_en"]:
                    return "table_caption_en"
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
        seen = {item.paragraph._p: item for item in self.paragraphs}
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
            if role in ("figure_caption", "table_caption", "figure_caption_en", "table_caption_en"):
                kind = role.split("_", 1)[0]
                above = self.profile[kind]["caption_position"] == "above"
                following = seen.get(next(node.itersiblings(tag=qn("w:p")), None))
                same_page = above or (following is not None and following.role == role + "_en")
                expected = {**expected, "keep_with_next": same_page}
            self.paragraph(info, expected)
            if role == "equation":
                self.equation(info)
            if expected.get("run_in") and (sep := expected["run_in_separator"]) in info.text:
                title = info.text.partition(sep)[0]
                role_name = self.roles[expected["run_in_role"]]["style"].casefold()
                styled = "".join(run.text for run in info.paragraph.runs
                                 if (self.format.run_style(run._r) or "").casefold() == role_name)
                self.report.check(info.where, "行内标题样式", styled, title)

    def paragraph(self, info, role):
        node = info.paragraph._p
        with step("解析实际段落和文字格式", combine=True):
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
        with step("解析实际段落和文字格式", combine=True):
            actual = self.format.run(info.paragraph._p, run, toc=(info.role or "").startswith("toc_"))
        expected = dict(role)
        expected["font_hansi"] = role.get("font_latin")
        # 正文的直接加粗可来自 Markdown 的强调，段落样式的粗细仍单独检查。
        if ((info.role in ("body", "abstract_body", "abstract_body_en") or role.get("run_in"))
                and role is self.roles[info.role] and text != "样式"):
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
            with step("解析实际段落和文字格式", combine=True):
                actual = self.format.run(p, run)["size_pt"]
            self.report.check(info.where, "原生公式字号（磅）", actual, expected, 0.1)
        if info.text:
            self.report.check(info.where, "公式编号前制表符", bool(p.xpath("w:r/w:tab")), True)
            styled = any(self.style_roles.get((self.format.run_style(run) or "").casefold()) == "equation_number"
                         for run in p.iter(qn("w:r")))
            self.report.check(info.where, "公式编号样式", styled, True)

    def section_rules(self):
        count = 0
        if settings := self.profile.get("subdocuments"):
            count = len(self.parts) if self.parts is not None else sum(
                info.role == settings["title_role"] for info in self.paragraphs
            )
        return list(section_rules(self.profile, count))

    def sections(self, updated, metadata):
        rules = self.section_rules()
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
            if "columns" in self.profile["page"]:
                columns = int(_attributes(section._sectPr, "cols").get("num", 1))
                check(where, "栏数", columns, self.profile["page"]["columns"])
            style = WD_SECTION_START.NEW_PAGE if rule["new_page"] else WD_SECTION_START.CONTINUOUS
            check(where, "分节符类型", section.start_type.name, style.name)
            check(where, "首页页眉页脚不同", section.different_first_page_header_footer, False)
            numbering = _attributes(section._sectPr, "pgNumType")
            check(where, "页码格式", numbering.get("fmt", "decimal"), rule["page_format"])
            check(where, "页码起始值", int(numbering["start"]) if "start" in numbering else None, rule["page_start"])
            first = next((item for item in self.paragraphs if item.section == i), None)
            if role := rule.get("title_role"):
                check(where, "首段标题", first.role if first else None, role)
            values = metadata
            if "part" in rule and first:
                part = self.parts[rule["part"]] if self.parts is not None else {"title": first.text}
                values = {**metadata, "title": part["title"]}
                check(where, "译文题名", first.text, part["title"])
                self._translation_section(i, part)
            for name, part in (("header", section.header), ("footer", section.footer)):
                self._page_story(i, name, part, rule, values, updated)

    def _translation_section(self, index, part):
        settings = self.profile["subdocuments"]
        paragraphs = [info for info in self.paragraphs if info.section == index]
        where = f"第 {index} 篇译文"
        check = self.report.check
        authors = [info.text for info in paragraphs if info.role == settings["author_role"]]
        sources = [info.text for info in paragraphs if info.role == settings["source_role"]]
        if "author-info" in part:
            check(where, "原文作者信息", authors, [part["author-info"]] if part["author-info"] else [])
        prefix = self.roles[settings["source_role"]]["text"]
        check(where, "出处行数量", len(sources), 1)
        if sources:
            check(where, "出处标签", sources[0].startswith(prefix), True)
            if "source" in part:
                check(where, "译文著录出处", sources[0], prefix + part["source"])
            if not self.parts and sources[0] == prefix:
                self.report.add_content(None, "译文缺少出处", "", "在该篇 Markdown 开头的 `---` 块内补 `source: 对应文献的key`，值从 `refs.bib` 取。", context=where)

    def _page_story(self, index, name, part, rule, metadata, updated):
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
        actual = "\n".join(p.text for p in part.paragraphs).strip(" \r\n")
        if name == "header":
            expected = header_text(rule, metadata)
            text, _, _ = actual.partition("\t") if anchors_page else (actual, "", "")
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
        check("目录", "目录域数量", len(toc_codes), int(self.has_toc))
        if not self.has_toc:
            return []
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
        if source_checked is False and (required := self.profile.get("required_chapters")):
            separator = self.profile["numbering"]["label_separator"]
            chapter_roles = {"heading_1"}
            generated_title = None
            if self.profile["bibliography"].get("numbered"):
                chapter_roles.add("bibliography_title")
                generated_title = self.roles["bibliography_title"]["text"]
            titles = [info.text.partition(separator)[2] for info in self.paragraphs if info.role in chapter_roles
                      and info.text.partition(separator)[0].isdigit()]
            for kind, title in chapter_issues(required, titles):
                self.report.add_content(None, kind, title, chapter_fix(kind, title, required, generated_title), context="正文")
        if not rules.get("check_content", True):
            return
        abstract = [info for info in self.paragraphs if info.role == division_role(self.profile, "abstract_zh")
                    and info.section == 1]
        if abstract and "zh_max_chars" in rules:
            count = len(re.findall(r"[\u3400-\u9fff]|[A-Za-z0-9]+", " ".join(info.text for info in abstract)))
            if count > rules["zh_max_chars"]:
                self.report.add_content(self.locations.abstract, "摘要字数超限", f"{count} 字",
                                        f"精简 `::: abstract` 块中的重复背景或措辞，将中文摘要缩到 {rules['zh_max_chars']} 字以内。",
                                        context=abstract[0].where)
        if source_checked:
            return
        for info in self.paragraphs:
            if info.role in (division_role(self.profile, "keywords_zh"), division_role(self.profile, "keywords_en")):
                language = "en" if info.role == "keywords_en" or info.section == 2 else "zh"
                label = self.roles[f"keywords_label_{language}"]["text"]
                separator = rules[f"keywords_{language}_separator"].strip()
                words = info.text.removeprefix(label).split(separator)
                count = sum(bool(word.strip()) for word in words)
                if not rules["keywords_min"] <= count <= rules["keywords_max"]:
                    block = "keywords" if language == "zh" else "keywords-en"
                    self.report.add_content(None, "关键词数量不符", f"{count} 个",
                                            f"增减 `::: {block}` 块的关键词，使其为 {rules['keywords_min']}–{rules['keywords_max']} 个，用 `{separator}` 分隔。",
                                            context=info.where)

    def matter(self, metadata):
        previous = -1
        check = self.report.check
        for block in self.blocks:
            role = block.get("title_role") or block.get("role")
            if role is None or block["id"] == "body":
                continue
            matches = [(index, info) for index, info in enumerate(self.paragraphs) if info.role == role]
            if not matches:
                if ("text" in block or "runs" in block) and metadata is not None:
                    expected = "".join(text for text, _ in meta_lines(block, metadata)).strip()
                    if expected:
                        check("全文", "文前或文后块", None, expected)
                continue
            index, info = matches[0]
            check(info.where, "文前与文后块顺序", index > previous, True)
            previous = index
            if metadata is not None and ("text" in block or "runs" in block):
                expected = "".join(text for text, _ in meta_lines(block, metadata)).strip()
                check(info.where, "字段内容", info.text, expected)
            if marker := block.get("superscript_marker"):
                expected = self.roles[block["marker_role"]]["style"].casefold()
                for run in info.paragraph.runs:
                    if marker in run.text:
                        check(info.where, "通讯作者标记样式", (self.format.run_style(run._r) or "").casefold(), expected)
