from functools import cache

from docx.oxml.ns import qn
from lxml import etree


def _attributes(node, tag):
    child = node.find(qn(f"w:{tag}"))
    return {etree.QName(key).localname: value for key, value in child.items()} if child is not None else {}


def _value(node, tag, default=None):
    child = node.find(qn(f"w:{tag}"))
    return child.get(qn("w:val"), default) if child is not None else default


def _on(value):
    return value not in ("0", "false", "off")


class Formatting:
    """读取 Word 继承后的格式。段落标记上的 rPr 与可见文字的 rPr 分开处理。"""

    def __init__(self, document):
        styles = document.styles.element
        self.styles = {node.get(qn("w:styleId")): node for node in styles.findall(qn("w:style"))}
        self.default_style = document.styles.default(1).style_id
        defaults = styles.find(qn("w:docDefaults"))
        self.default_p = defaults.find(f"{qn('w:pPrDefault')}/{qn('w:pPr')}") if defaults is not None else None
        self.default_r = defaults.find(f"{qn('w:rPrDefault')}/{qn('w:rPr')}") if defaults is not None else None
        self.fonts = self._theme_fonts(document)
        self._chain = cache(self._style_chain)

    @staticmethod
    def _theme_fonts(document):
        scheme = None
        for rel in document.part.rels.values():
            if rel.reltype.endswith("/theme"):
                scheme = etree.fromstring(rel.target_part.blob).find(
                    f".//{qn('a:fontScheme')}"
                )
                break
        if scheme is None:
            return {}
        language = _attributes(document.settings.element, "themeFontLang").get("eastAsia", "zh-CN")
        script = {"zh-TW": "Hant", "zh-HK": "Hant", "ja-JP": "Jpan", "ko-KR": "Hang"}.get(language, "Hans")
        fonts = {}
        for group in ("major", "minor"):
            element = scheme.find(qn(f"a:{group}Font"))
            if element is None:
                continue
            latin = element.find(qn("a:latin"))
            eastern = element.find(qn("a:ea"))
            regional = element.find(f"{qn('a:font')}[@script='{script}']")
            if latin is not None:
                fonts[f"{group}HAnsi"] = fonts[f"{group}Ascii"] = latin.get("typeface")
            east_asia = eastern.get("typeface") if eastern is not None else None
            fonts[f"{group}EastAsia"] = east_asia or (regional.get("typeface") if regional is not None else None)
        return fonts

    def _style_chain(self, style_id):
        chain, seen = [], set()
        while style_id in self.styles and style_id not in seen:
            seen.add(style_id)
            style = self.styles[style_id]
            chain.append(style)
            style_id = _value(style, "basedOn")
        return tuple(reversed(chain))

    def style_id(self, node, tag, default=None):
        properties = node.find(qn("w:pPr" if tag == "pStyle" else "w:rPr"))
        return _value(properties, tag, default) if properties is not None else default

    def style_name(self, style_id):
        return _value(self.styles[style_id], "name", style_id) if style_id in self.styles else style_id

    def run_style(self, run):
        return self.style_name(self.style_id(run, "rStyle"))

    def paragraph_style(self, paragraph):
        return self.style_name(self.style_id(paragraph, "pStyle", self.default_style))

    @staticmethod
    def _parts(styles, tag):
        return (node for style in styles if (node := style.find(qn(f"w:{tag}"))) is not None)

    def paragraph(self, paragraph):
        chain = self._chain(self.style_id(paragraph, "pStyle", self.default_style))
        layers = (self.default_p, *self._parts(chain, "pPr"), paragraph.find(qn("w:pPr")))
        values = {"alignment": "left", "page_break_before": False,
                  "keep_with_next": False, "keep_lines": False}
        indents, spacing, tabs = {}, {}, {}
        border = None
        for layer in layers:
            if layer is None:
                continue
            indent = _attributes(layer, "ind")
            for alternate, canonical in (("start", "left"), ("startChars", "leftChars"),
                                         ("end", "right"), ("endChars", "rightChars")):
                if alternate in indent:
                    indent[canonical] = indent[alternate]
            for group in (("hanging", "hangingChars"), ("firstLine", "firstLineChars")):
                other = ("firstLine", "firstLineChars") if group[0] == "hanging" else ("hanging", "hangingChars")
                if any(key in indent for key in group):
                    for key in other:
                        indents.pop(key, None)
            indents.update(indent)
            spacing.update(_attributes(layer, "spacing"))
            for tag, key in (("keepNext", "keep_with_next"), ("keepLines", "keep_lines"),
                             ("pageBreakBefore", "page_break_before")):
                if layer.find(qn(f"w:{tag}")) is not None:
                    values[key] = _on(_value(layer, tag, "1"))
            align = _value(layer, "jc")
            if align:
                values["alignment"] = "justify" if align == "both" else align
            for tab in layer.findall(f"{qn('w:tabs')}/{qn('w:tab')}"):
                position = int(tab.get(qn("w:pos")))
                kind = tab.get(qn("w:val"))
                if kind == "clear":
                    tabs.pop(position, None)
                else:
                    tabs[position] = (kind, tab.get(qn("w:leader"), "none"))
            rule = layer.find(f"{qn('w:pBdr')}/{qn('w:bottom')}")
            if rule is not None:
                border = {etree.QName(k).localname: v for k, v in rule.items()}
            level = _value(layer, "outlineLvl")
            if level is not None:
                values["outline_level"] = int(level) + 1

        values["first_line_chars"] = _delta(indents, "firstLineChars", "hangingChars", 100)
        values["first_line_pt"] = _delta(indents, "firstLine", "hanging", 20)
        for side in ("left", "right"):
            values[f"{side}_indent_chars"] = int(indents[f"{side}Chars"]) / 100 if f"{side}Chars" in indents else None
            values[f"{side}_indent_pt"] = int(indents.get(side, 0)) / 20
        for position in ("before", "after"):
            if _on(spacing.get(f"{position}Autospacing", "0")):
                distance = "自动"
            elif f"{position}Lines" in spacing:
                distance = f"{int(spacing[f'{position}Lines']) / 100:g} 行"
            else:
                distance = int(spacing.get(position, 0)) / 20
            values[f"space_{position}_pt"] = distance
        rule = spacing.get("lineRule", "auto")
        values["line_spacing"] = (int(spacing.get("line", 240)) / 240 if rule == "auto"
                                  else f"{rule} {int(spacing.get('line', 0)) / 20:g} 磅")
        values["right_tabs"] = {pt: leader for pt, (kind, leader) in tabs.items() if kind == "right"}
        values["bottom_border"] = border
        return values

    def run(self, paragraph, run, *, toc=False):
        paragraph_chain = self._chain(self.style_id(paragraph, "pStyle", self.default_style))
        style = self.style_id(run, "rStyle")
        # TOC 域在屏幕和打印中按目录样式显示链接文字。
        character_chain = () if toc and (self.style_name(style) or "").casefold() == "hyperlink" else self._chain(style)
        values = {"font_east_asia": None, "font_latin": None, "font_hansi": None,
                  "size_pt": None, "bold": False, "vertical_align": "baseline",
                  "character_spacing_pt": 0, "color": "000000", "underline": "none"}
        self._run_properties(values, self.default_r)
        for layer in self._parts((*paragraph_chain, *character_chain), "rPr"):
            self._run_properties(values, layer, toggle=True)
        self._run_properties(values, run.find(qn("w:rPr")))
        return values

    def _run_properties(self, values, layer, *, toggle=False):
        if layer is None:
            return
        attributes = _attributes(layer, "rFonts")
        for field, name in (("font_east_asia", "eastAsia"), ("font_latin", "ascii"), ("font_hansi", "hAnsi")):
            if theme := attributes.get(f"{name}Theme"):
                values[field] = self.fonts.get(theme) or attributes.get(name) or theme
            elif name in attributes:
                values[field] = attributes[name]
        for tag, field, divisor in (("sz", "size_pt", 2), ("spacing", "character_spacing_pt", 20)):
            if (value := _value(layer, tag)) is not None:
                values[field] = int(value) / divisor
        for tag, field in (("color", "color"), ("u", "underline"), ("vertAlign", "vertical_align")):
            if layer.find(qn(f"w:{tag}")) is not None and (value := _value(
                layer, tag, "single" if tag == "u" else None
            )) is not None:
                values[field] = "000000" if field == "color" and value == "auto" else value.upper() if field == "color" else value
        if layer.find(qn("w:b")) is not None:
            bold = _on(_value(layer, "b", "1"))
            values["bold"] = (values["bold"] != bold) if toggle else bold


def _delta(values, positive, negative, divisor):
    if positive in values:
        return int(values[positive]) / divisor
    if negative in values:
        return -int(values[negative]) / divisor
    return None
