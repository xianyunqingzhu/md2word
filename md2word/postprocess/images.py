from math import isfinite

from docx.oxml.ns import qn

from .paragraphs import bookmarked_blocks


FIGURE_DESCRIPTION_PREFIX = "md2word:"


def width_fraction(value, default):
    if value and not value.endswith("%"):
        raise ValueError(f"图片宽度需要写成百分比。实际为 {value}。")
    fraction = float(value[:-1]) / 100 if value else default
    if not isfinite(fraction) or fraction <= 0:
        raise ValueError(f"图片宽度无效。实际为 {value or fraction}。")
    return fraction


def apply(document, settings, widths, text_width, targets, bookmarks):
    shapes = document.inline_shapes
    if len(shapes) != len(widths):
        raise ValueError(f"文稿有 {len(widths)} 张图片，Pandoc 在 DOCX 中写入了 {len(shapes)} 张。请核对图片路径。")
    for shape, value in zip(shapes, widths, strict=True):
        fraction = width_fraction(value, settings["default_width"])
        if not shape.width:
            raise ValueError("Pandoc 生成的图片宽度为 0。")
        width = round(text_width * fraction)
        shape.height = round(shape.height * width / shape.width)
        shape.width = width

    for target in targets:
        if target["type"] != "figure" or not target["label"]:
            continue
        for block in bookmarked_blocks(bookmarks[target["marker"]]):
            for inline in block.iter(qn("wp:inline")):
                props = inline.find(qn("wp:docPr"))
                if props.get("descr") and not props.get("title"):
                    props.set("title", props.get("descr"))
                props.set("descr", FIGURE_DESCRIPTION_PREFIX + target["label"])
