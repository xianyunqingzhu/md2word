from docx.oxml import OxmlElement
from docx.oxml.ns import qn


def element(name, **attributes):
    return OxmlElement(f"w:{name}", attrs={
        qn(f"w:{key}"): str(value) for key, value in attributes.items()
    })


def add(parent, name, **attributes):
    child = element(name, **attributes)
    parent.append(child)
    return child


def remove(parent, *names):
    for name in names:
        for child in parent.findall(qn(f"w:{name}")):
            parent.remove(child)


def border(parent, edge, width_pt, color):
    if width_pt:
        add(parent, edge, val="single", sz=round(width_pt * 8), color=color)
    else:
        add(parent, edge, val="nil")


def table_borders(borders, settings):
    inner_vertical = settings["header_border_pt"] if settings["vertical_borders"] else 0
    for edge, width in (
        ("top", settings["top_border_pt"]), ("left", inner_vertical),
        ("bottom", settings["bottom_border_pt"]), ("right", inner_vertical),
        ("insideH", 0), ("insideV", inner_vertical),
    ):
        border(borders, edge, width, settings["border_color"])
