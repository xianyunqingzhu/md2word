from itertools import accumulate

from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.shared import Twips
from docx.table import _Cell

from ..ooxml import border, element, remove, table_borders
from .paragraphs import apply_style


def _fit_width(table, width):
    properties = table._tbl.tblPr
    remove(properties, "tblW", "tblInd")
    properties.insert_element_before(element("tblW", w=width, type="dxa"), "w:jc", "w:tblBorders", "w:tblLayout")
    table.autofit = False
    columns = list(table.columns)
    weights = [column.width or 0 for column in columns]
    if not all(weights):
        weights = [1] * len(columns)
    total_weight = sum(weights)
    edges = [0, *(round(total * width / total_weight) for total in accumulate(weights))]
    for i, column in enumerate(columns):
        column.width = Twips(edges[i + 1] - edges[i])
    return edges


def apply(document, profile, text_width):
    settings = profile["table"]
    roles = profile["roles"]
    for table in document.tables:
        table.style = roles["table_style"]["style"]
        table.alignment = WD_TABLE_ALIGNMENT[settings["alignment"].upper()]
        edges = _fit_width(table, text_width.twips)
        properties = table._tbl.tblPr
        remove(properties, "tblBorders")
        borders = element("tblBorders")
        properties.insert_element_before(borders, "w:shd", "w:tblLayout", "w:tblCellMar", "w:tblLook")
        table_borders(borders, settings)

        rows = list(table.rows)
        for i, row in enumerate(rows):
            row_properties = row._tr.get_or_add_trPr()
            remove(row_properties, "cantSplit")
            if not settings["allow_split"]:
                row_properties.insert_element_before(element("cantSplit"), "w:trHeight", "w:tblHeader",
                                                     "w:tblCellSpacing", "w:jc", "w:hidden")
            column = row.grid_cols_before
            for tc in row._tr.tc_lst:
                cell = _Cell(tc, table)
                end = column + tc.grid_span
                cell.width = Twips(edges[end] - edges[column])
                column = end
                cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT[settings["cell_vertical_alignment"].upper()]
                cell_properties = tc.get_or_add_tcPr()
                remove(cell_properties, "tcBorders")
                if i == 0:
                    cell_borders = element("tcBorders")
                    cell_properties.insert_element_before(cell_borders, "w:shd", "w:noWrap", "w:tcMar",
                                                          "w:textDirection", "w:tcFitText", "w:vAlign")
                    border(cell_borders, "bottom", settings["header_border_pt"], settings["border_color"])
                for paragraph in cell.paragraphs:
                    apply_style(paragraph, roles["table_body"]["style"])
                    paragraph.paragraph_format.keep_with_next = not settings["allow_split"] and i < len(rows) - 1
                    # 清掉原稿表头的直接粗体，按模板表格正文样式显示。
                    for properties in paragraph._p.iter(qn("w:rPr")):
                        remove(properties, "b", "bCs")
