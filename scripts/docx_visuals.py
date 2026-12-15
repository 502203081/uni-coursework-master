"""Word 图表、题注和容器宽度的确定性排版。"""

from __future__ import annotations

import re
import unicodedata
from copy import deepcopy

from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, Twips
from docx.table import Table
from docx.text.paragraph import Paragraph

PAD = {"top": 90, "left": 140, "bottom": 90, "right": 140}
MIN_CHAR_TWIPS = 105
NUMERIC = re.compile(r"[+−-]?(?:\d+(?:[.,]\d+)*|\.\d+)(?:[eE][+−-]?\d+)?(?:\s?%)?")


def element(name, **attributes):
    node = OxmlElement(name)
    for key, value in attributes.items():
        node.set(qn(f"w:{key}"), str(value))
    return node


def put(parent, node, *successors):
    existing = parent.find(node.tag)
    if existing is not None:
        parent.replace(existing, node)
    else:
        parent.insert_element_before(node, *successors)


def display_width(value):
    return sum(2 if unicodedata.east_asian_width(char) in {"F", "W"} else 1
               for char in value if not unicodedata.combining(char))


def column_layout(rows, total):
    columns = list(zip(*rows))
    weights, floors, long_columns = [], [], []
    for column in columns:
        widest = max(map(display_width, column))
        longest_body = max((display_width(value) for value in column[1:]), default=0)
        numeric = all(NUMERIC.fullmatch(value) or value in {"—", "未测", "不适用", "[实测填入]"}
                      for value in column[1:])
        long_columns.append(longest_body > 14 and not numeric)
        # 短词尽量整词放下；长句列至少能容纳 6 个汉字左右，再参与加权分配。
        floor_units = min(12, widest) if longest_body > 14 else min(14, widest)
        floors.append(PAD["left"] + PAD["right"] + max(5, floor_units) * MIN_CHAR_TWIPS + 60)
        weights.append(max(5, widest))
    if sum(floors) > total:
        raise ValueError("表格容器过窄，无法保住单元格留白与短词；请调整表结构或改用正文")
    count = len(columns)
    limit = 1.0 if count == 1 else (0.76 if count == 2 else 0.61)
    caps = [max(floor, round(total * limit)) for floor in floors]
    low, high = 0.0, float(total)
    for _ in range(40):
        factor = (low + high) / 2
        size = sum(max(lo, min(hi, weight * factor)) for lo, hi, weight in zip(floors, caps, weights))
        if size < total:
            low = factor
        else:
            high = factor
    exact = [max(lo, min(hi, weight * high)) for lo, hi, weight in zip(floors, caps, weights)]
    widths = [int(value) for value in exact]
    remaining = total - sum(widths)
    for index in sorted(range(count), key=lambda i: exact[i] - widths[i], reverse=True):
        if remaining > 0 and widths[index] < caps[index]:
            widths[index] += 1
            remaining -= 1
    if remaining:
        raise ValueError("无法为当前表格分配稳定列宽")
    return widths, long_columns


def visual_paragraph(p, *, center=True, before=0, after=0, keep_next=False, keep_lines=True):
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER if center else WD_ALIGN_PARAGRAPH.LEFT
    fmt = p.paragraph_format
    fmt.line_spacing = 1.0
    fmt.space_before, fmt.space_after = Pt(before), Pt(after)
    fmt.left_indent = fmt.right_indent = fmt.first_line_indent = Pt(0)
    fmt.keep_with_next, fmt.keep_together = keep_next, keep_lines
    p_pr = p._p.get_or_add_pPr()
    for name in ("firstLineChars", "leftChars", "rightChars"):
        p_pr.ind.set(qn(f"w:{name}"), "0")
    put(p_pr, element("w:contextualSpacing", val=0), "w:mirrorIndents", "w:jc", "w:rPr")
    put(p_pr, element("w:snapToGrid", val=0), "w:spacing", "w:ind", "w:contextualSpacing", "w:jc", "w:rPr")


def clean_marker_style(props):
    """保留字号、字族、粗体等，移除占位提示专用格式。"""
    if props is None:
        return
    for tag in ('w:vanish', 'w:webHidden', 'w:specVanish', 'w:highlight', 'w:color', 'w:shd'):
        for child in props.findall(qn(tag)):
            props.remove(child)


def template_paragraph(owner, anchor, value):
    p = owner.add_paragraph()
    if anchor._p.pPr is not None:
        p_pr = deepcopy(anchor._p.pPr)
        for tag in ("w:sectPr", "w:pPrChange", "w:numPr"):
            child = p_pr.find(qn(tag))
            if child is not None:
                p_pr.remove(child)
        clean_marker_style(p_pr.find(qn('w:rPr')))
        p._p.insert(0, p_pr)
    run = p.add_run(value)
    reference = next((item for item in anchor.runs if item.text.strip()), None)
    if reference is not None and reference._r.rPr is not None:
        run._r.insert(0, deepcopy(reference._r.rPr))
    clean_marker_style(run._r.rPr)
    run.font.hidden = False
    return p


def visual_text(p, value, *, bold=False):
    run = p.add_run(value)
    run.font.name, run.font.size, run.bold = "Times New Roman", Pt(10.5), bold
    fonts = run._element.get_or_add_rPr().get_or_add_rFonts()
    fonts.set(qn("w:eastAsia"), "宋体")
    return run


def caption(owner, value, *, above, bold=False, start_page=False):
    p = owner.add_paragraph(style="报告题注")
    visual_paragraph(p, before=6 if above else 4, after=4 if above else 6, keep_next=above)
    p.paragraph_format.page_break_before = start_page
    visual_text(p, value, bold=bold)
    return p


def borders(style):
    node = element("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        if style == "grid" or edge in {"top", "bottom"}:
            node.append(element(f"w:{edge}", val="single", sz=5 if style == "grid" else 12,
                                color="444444" if style == "grid" else "000000"))
        else:
            node.append(element(f"w:{edge}", val="nil"))
    return node


def add_table(owner, rows, value, available, *, nested, style, bold, start_page):
    width = round(available * 0.92) if nested else available
    widths, long_columns = column_layout(rows, width)
    title = caption(owner, value, above=True, bold=bold, start_page=start_page)
    cols = len(widths)
    table = owner.add_table(rows=len(rows), cols=cols)
    if "Normal Table" in table.part.document.styles:
        table.style = "Normal Table"
    table.alignment, table.autofit = WD_TABLE_ALIGNMENT.CENTER, False
    pr = table._tbl.tblPr
    put(pr, element("w:tblLook", val="0600", firstRow=0, lastRow=0, firstColumn=0,
                    lastColumn=0, noHBand=1, noVBand=1))
    put(pr, element("w:tblW", w=width, type="dxa"))
    put(pr, borders(style), "w:shd", "w:tblLayout", "w:tblCellMar", "w:tblLook")
    put(pr, element("w:tblInd", w=0, type="dxa"), "w:tblBorders", "w:tblLayout")
    for column, column_width in zip(table.columns, widths):
        column.width = Twips(column_width)
    for index, (row, values) in enumerate(zip(table.rows, rows)):
        props = row._tr.get_or_add_trPr()
        props.append(element("w:cantSplit"))
        if index == 0:
            props.append(element("w:tblHeader"))
        for col, (cell, value) in enumerate(zip(row.cells, values)):
            cell.width = Twips(widths[col])
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            cell_pr = cell._tc.get_or_add_tcPr()
            if index == 0 and style == "three_line":
                line = element("w:tcBorders")
                line.append(element("w:bottom", val="single", sz=6, color="000000"))
                put(cell_pr, line, "w:shd", "w:noWrap", "w:tcMar", "w:vAlign")
            if index == 0 and style == "grid":
                put(cell_pr, element("w:shd", val="clear", color="auto", fill="F2F2F2"),
                    "w:noWrap", "w:tcMar", "w:vAlign")
            margins = element("w:tcMar")
            for edge, amount in PAD.items():
                margins.append(element(f"w:{edge}", w=amount, type="dxa"))
            put(cell_pr, margins, "w:textDirection", "w:tcFitText", "w:vAlign")
            p = cell.paragraphs[0]
            p.style = "报告表格"
            visual_paragraph(p, center=index == 0 or not long_columns[col],
                             keep_next=index < len(rows) - 1)
            visual_text(p, value, bold=index == 0)
    if nested:
        # Word 要求单元格最后保留段落；同时给表后留出适度空白。
        spacer = owner.paragraphs[-1]
        spacer.style = "报告留白"
        visual_paragraph(spacer, after=3, keep_lines=False)
    return title


def _dimension(node, base):
    if node is None:
        return 0
    try:
        raw = int(node.get(qn("w:w"), "0"))
    except ValueError:
        return 0
    kind = node.get(qn("w:type"), "dxa")
    if kind == "dxa":
        return max(0, raw)
    if kind == "pct":
        return max(0, round(base * raw / 5000))
    return 0


def cell_available(table: Table, row_index, cell, page_width):
    pr = table._tbl.tblPr
    tc_pr = cell._tc.get_or_add_tcPr()
    table_preferred = _dimension(pr.find(qn("w:tblW")), page_width) or page_width
    table_limit = min(page_width, table_preferred)
    grids = [column.width.twips if column.width is not None else 0 for column in table.columns]
    row = table.rows[row_index]
    physical = row._tr.tc_lst
    grid_start = row.grid_cols_before + sum(tc.grid_span for tc in physical[:physical.index(cell._tc)])
    grid_width = sum(grids[grid_start:grid_start + cell.grid_span])
    if sum(grids) > table_limit and grid_width:
        grid_width = round(grid_width * table_limit / sum(grids))
    preferred = _dimension(tc_pr.find(qn("w:tcW")), table_limit)
    estimate = table_limit * cell.grid_span / max(1, len(grids))
    constraints = [value for value in (grid_width, preferred) if value]
    width = min(table_limit, *constraints) if constraints else round(estimate)
    margin_sources = [tc_pr.find(qn("w:tcMar")), pr.find(qn("w:tblCellMar"))]
    checked = set()
    table_style = table.style
    while table_style is not None and table_style.style_id not in checked:
        checked.add(table_style.style_id)
        style_pr = table_style.element.find(qn("w:tblPr"))
        if style_pr is not None:
            margin_sources.append(style_pr.find(qn("w:tblCellMar")))
        table_style = table_style.base_style

    def side_margin(edge, logical):
        for margins in margin_sources:
            if margins is None:
                continue
            for name in (logical, edge):
                item = margins.find(qn(f"w:{name}"))
                if item is not None:
                    return _dimension(item, width)
        return 108

    return width - side_margin("left", "start") - side_margin("right", "end")


def move_new_content(cell, old_children, anchor: Paragraph):
    """把在末尾构造出的块放到模板占位处，保留其余段落。"""
    new_children = [part for part in cell._tc if part not in old_children]
    for part in new_children:
        anchor._p.addprevious(part)
    cell._tc.remove(anchor._p)
    if cell._tc[-1].tag != qn("w:p"):
        cell.add_paragraph()
