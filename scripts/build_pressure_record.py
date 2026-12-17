#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""生成《压力校准与检验记录》。

同一内管可以校准多次、检验多次。检验行填写「对应校准序号」，
重校行填写「依据检验序号」，并在「关系一览」按时间串起来。

依赖：python-docx
运行：python3 scripts/build_pressure_record.py
"""

from __future__ import annotations

from pathlib import Path

from docx import Document
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Mm, Pt, RGBColor

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "压力校准与检验记录.docx"

LW = 27.6  # 横向正文宽度 cm
PW = 18.0  # 纵向正文宽度 cm

N_CAL, N_INSP = 5, 6
N_QI, N_Q, N_OV = 5, 4, 10
N_X_CAL, N_X_INSP, N_X_OV = 4, 4, 3

NAVY = "1B4F72"
GREEN = "0E6B4C"
GOLD = "8A5A00"
INK = "1F2933"
MUTED = "5C6B7A"
WHITE = "FFFFFF"
LINE = "9AA8B5"
LINE_STRONG = "5E7384"
H_NORMAL = "E4EDF5"
H_UP = "E7F0F8"
H_DN = "F1F4F8"
H_REL = "F8E3C0"
D_REL = "FFF6E8"
D_SEQ = "F4F7FB"
D_LABEL = "F4F7FB"
CREAM = "FFF8EE"
EXAMPLE = "FFF1E6"
EXAMPLE_INK = "9A3412"
OK_GREEN = "176C3A"
BAD_RED = "B42318"

W_CAL = [1.40, 3.40, 4.30, 2.00, 2.00, 2.00, 2.00, 2.00, 2.00, 1.80, 2.50, 2.20]
W_INSP = [1.40, 3.40, 4.20, 2.70, 1.70, 2.00, 2.00, 2.00, 2.00, 2.00, 2.20, 2.00]
W_OV = [1.40, 4.20, 2.60, 1.80, 11.80, 5.80]
W_CAL_X = [1.30, 3.10, 1.50, 4.10, 1.90, 1.90, 1.90, 1.90, 1.90, 1.90, 1.70, 2.50, 2.00]
W_INSP_X = [1.30, 3.00, 1.50, 3.60, 2.50, 1.60, 1.90, 1.90, 1.90, 1.90, 1.90, 2.20, 2.40]


def cm_twip(cm: float) -> str:
    return str(int(round(cm * 1440 / 2.54)))


def check_sum(widths: list[float], total: float, name: str) -> None:
    got = round(sum(widths), 2)
    if abs(got - total) > 0.051:
        raise SystemExit(f"{name} 列宽合计 {got}，应为 {total}")


def set_font(run, size, bold=False, color=INK, east="宋体", west="Calibri"):
    run.bold = bold
    run.italic = False
    run.font.size = Pt(size)
    run.font.name = west
    if color:
        run.font.color.rgb = RGBColor.from_string(color)
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:ascii"), west)
    rFonts.set(qn("w:hAnsi"), west)
    rFonts.set(qn("w:cs"), west)
    rFonts.set(qn("w:eastAsia"), east)
    lang = rPr.find(qn("w:lang"))
    if lang is None:
        lang = OxmlElement("w:lang")
        rPr.append(lang)
    lang.set(qn("w:val"), "en-US")
    lang.set(qn("w:eastAsia"), "zh-CN")


def shade(cell, fill: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("w:shd")):
        tcPr.remove(old)
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    tcPr.append(shd)


def set_margins(cell, top=36, bottom=36, left=46, right=46) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("w:tcMar")):
        tcPr.remove(old)
    mar = OxmlElement("w:tcMar")
    for edge, val in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
        node = OxmlElement(f"w:{edge}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        mar.append(node)
    tcPr.append(mar)


def valign(cell) -> None:
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


def align_of(name: str):
    return {
        "center": WD_ALIGN_PARAGRAPH.CENTER,
        "left": WD_ALIGN_PARAGRAPH.LEFT,
        "right": WD_ALIGN_PARAGRAPH.RIGHT,
    }[name]


def put(
    cell,
    text,
    *,
    size=9,
    bold=False,
    color=INK,
    align="center",
    fill=None,
    east="宋体",
    west="Calibri",
    pad=(36, 36, 46, 46),
):
    if fill:
        shade(cell, fill)
    valign(cell)
    set_margins(cell, *pad)
    paragraphs = list(cell.paragraphs)
    p0 = paragraphs[0]
    for extra in paragraphs[1:]:
        extra._element.getparent().remove(extra._element)
    p0.alignment = align_of(align)
    pf = p0.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = 1.0
    for run in list(p0.runs):
        run._element.getparent().remove(run._element)
    lines = "" if text is None else str(text)
    parts = lines.split("\n")
    run = p0.add_run(parts[0])
    set_font(run, size, bold, color, east, west)
    for line in parts[1:]:
        np = cell.add_paragraph()
        np.alignment = p0.alignment
        np.paragraph_format.space_before = Pt(0)
        np.paragraph_format.space_after = Pt(0)
        np.paragraph_format.line_spacing = 1.0
        nr = np.add_run(line)
        set_font(nr, size, bold, color, east, west)


def row_height(row, cm: float) -> None:
    trPr = row._tr.get_or_add_trPr()
    for old in trPr.findall(qn("w:trHeight")):
        trPr.remove(old)
    node = OxmlElement("w:trHeight")
    node.set(qn("w:val"), cm_twip(cm))
    node.set(qn("w:hRule"), "atLeast")
    trPr.append(node)
    if trPr.find(qn("w:cantSplit")) is None:
        trPr.append(OxmlElement("w:cantSplit"))


def mark_header(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    if trPr.find(qn("w:tblHeader")) is None:
        trPr.append(OxmlElement("w:tblHeader"))


def assert_grid(table, ncols: int) -> None:
    for tr in table._tbl.tr_lst:
        total = 0
        for tc in tr.tc_lst:
            span = 1
            tcPr = tc.tcPr
            if tcPr is not None:
                gs = tcPr.find(qn("w:gridSpan"))
                if gs is not None:
                    span = int(gs.get(qn("w:val")))
            total += span
        if total != ncols:
            raise SystemExit(f"表格列跨度 {total} 与列数 {ncols} 不一致")


def apply_widths(table, widths: list[float]) -> None:
    assert_grid(table, len(widths))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    tbl = table._tbl
    tblPr = tbl.tblPr
    for tag in ("w:tblW", "w:tblLayout", "w:jc", "w:tblInd"):
        for old in tblPr.findall(qn(tag)):
            tblPr.remove(old)
    tblW = OxmlElement("w:tblW")
    tblW.set(qn("w:w"), cm_twip(sum(widths)))
    tblW.set(qn("w:type"), "dxa")
    tblPr.append(tblW)
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tblPr.append(layout)
    jc = OxmlElement("w:jc")
    jc.set(qn("w:val"), "center")
    tblPr.append(jc)
    ind = OxmlElement("w:tblInd")
    ind.set(qn("w:w"), "0")
    ind.set(qn("w:type"), "dxa")
    tblPr.append(ind)

    grid = tbl.find(qn("w:tblGrid"))
    if grid is None:
        grid = OxmlElement("w:tblGrid")
        tblPr.addnext(grid)
    else:
        for child in list(grid):
            grid.remove(child)
    for width in widths:
        col = OxmlElement("w:gridCol")
        col.set(qn("w:w"), cm_twip(width))
        grid.append(col)

    for tr in tbl.tr_lst:
        col = 0
        for tc in tr.tc_lst:
            span = 1
            tcPr = tc.get_or_add_tcPr()
            gs = tcPr.find(qn("w:gridSpan"))
            if gs is not None:
                span = int(gs.get(qn("w:val")))
            total = sum(widths[col : col + span])
            for old in tcPr.findall(qn("w:tcW")):
                tcPr.remove(old)
            tcW = OxmlElement("w:tcW")
            tcW.set(qn("w:w"), cm_twip(total))
            tcW.set(qn("w:type"), "dxa")
            tcPr.append(tcW)
            col += span

    borders = tblPr.find(qn("w:tblBorders"))
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        tblPr.append(borders)
    else:
        for child in list(borders):
            borders.remove(child)
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        inner = edge.startswith("inside")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "4" if inner else "8")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), LINE if inner else LINE_STRONG)
        borders.append(el)

    # 去掉模板表格样式，避免和手工边框抢格式
    for old in tblPr.findall(qn("w:tblStyle")):
        tblPr.remove(old)


def merge(table, r1, c1, r2, c2):
    table.cell(r1, c1).merge(table.cell(r2, c2))


def new_table(doc, nrows: int, ncols: int):
    table = doc.add_table(rows=nrows, cols=ncols)
    tblPr = table._tbl.tblPr
    for old in tblPr.findall(qn("w:tblStyle")):
        tblPr.remove(old)
    return table


def spacer(doc, pt=4):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = 1.0
    run = p.add_run("")
    set_font(run, max(pt, 1))
    return p


def start_new_page(doc) -> None:
    """下一段从新页开始。放在页尾的硬分页会在页面刚满时多出一张空白页。"""
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.page_break_before = True
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    pf.line_spacing = Pt(1)
    run = p.add_run("")
    set_font(run, 1)


def add_text(
    doc,
    text,
    *,
    size=10.5,
    bold=False,
    color=INK,
    before=2,
    after=2,
    align="left",
    east="宋体",
    indent=0,
    keep=False,
):
    p = doc.add_paragraph()
    p.alignment = align_of(align)
    pf = p.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing = 1.08
    if indent:
        pf.left_indent = Cm(indent)
    if keep:
        pPr = p._p.get_or_add_pPr()
        if pPr.find(qn("w:keepNext")) is None:
            pPr.append(OxmlElement("w:keepNext"))
    run = p.add_run(text)
    set_font(run, size, bold, color, east)
    return p


def heading(doc, text: str):
    return add_text(
        doc,
        text,
        size=13,
        bold=True,
        color=NAVY,
        before=9,
        after=3,
        east="微软雅黑",
        keep=True,
    )


def band(doc, text: str, fill: str, width: float, size=11, height=0.70):
    table = new_table(doc, 1, 1)
    put(
        table.cell(0, 0),
        text,
        size=size,
        bold=True,
        color=WHITE,
        align="left",
        fill=fill,
        east="微软雅黑",
        pad=(50, 50, 100, 80),
    )
    row_height(table.rows[0], height)
    apply_widths(table, [width])
    return table


def two_band(doc, left: str, right: str, fill: str, width: float, left_w: float):
    table = new_table(doc, 1, 2)
    put(
        table.cell(0, 0),
        left,
        size=11,
        bold=True,
        color=WHITE,
        align="left",
        fill=fill,
        east="微软雅黑",
        pad=(40, 40, 90, 60),
    )
    put(
        table.cell(0, 1),
        right,
        size=9,
        bold=True,
        color=WHITE,
        align="right",
        fill=fill,
        east="微软雅黑",
        pad=(40, 40, 60, 90),
    )
    row_height(table.rows[0], 0.66)
    apply_widths(table, [left_w, round(width - left_w, 2)])
    return table


def note_bar(doc, text: str, width: float, fill=CREAM, color=GOLD, size=8.5):
    table = new_table(doc, 1, 1)
    put(
        table.cell(0, 0),
        text,
        size=size,
        bold=False,
        color=color,
        align="left",
        fill=fill,
        pad=(50, 50, 80, 80),
    )
    row_height(table.rows[0], 0.55)
    apply_widths(table, [width])
    return table


def conclusion_color(text: str) -> str:
    value = text.strip()
    if value.startswith("不合格"):
        return BAD_RED
    if value.startswith("合格"):
        return OK_GREEN
    return INK


def header_cell(table, r, c, text, fill, color=NAVY):
    put(
        table.cell(r, c),
        text,
        size=8,
        bold=True,
        color=color,
        align="center",
        fill=fill,
        pad=(28, 28, 30, 30),
    )


def paint_data_row(table, r, values, fills, colors, row_h):
    for c, value in enumerate(values):
        weight = c == 0 or (colors[c] in (OK_GREEN, BAD_RED))
        put(
            table.cell(r, c),
            value,
            size=9 if c else 8.5,
            bold=weight or c == 0,
            color=colors[c],
            align="center",
            fill=fills[c],
            pad=(24, 24, 30, 30),
        )
    row_height(table.rows[r], row_h)


def seq_color():
    return NAVY


def make_cal_table(doc, rows, widths, row_h=0.70):
    table = new_table(doc, 2 + len(rows), 12)
    merge(table, 0, 0, 1, 0)
    merge(table, 0, 1, 1, 1)
    merge(table, 0, 2, 1, 2)
    merge(table, 0, 3, 0, 8)
    merge(table, 0, 9, 0, 10)
    merge(table, 0, 11, 1, 11)
    header_cell(table, 0, 0, "序号", H_NORMAL)
    header_cell(table, 0, 1, "内管编号", H_NORMAL)
    header_cell(table, 0, 2, "校准时间", H_NORMAL)
    header_cell(table, 0, 3, "校准系数", H_NORMAL)
    header_cell(table, 0, 9, "与检验的关系", H_REL, GOLD)
    header_cell(table, 0, 11, "记录人", H_NORMAL)
    for col, text, fill in (
        (3, "上k", H_UP),
        (4, "上b", H_UP),
        (5, "上R", H_UP),
        (6, "下k", H_DN),
        (7, "下b", H_DN),
        (8, "下R", H_DN),
        (9, "校准性质", H_REL),
        (10, "依据检验序号", H_REL),
    ):
        header_cell(table, 1, col, text, fill, GOLD if col >= 9 else NAVY)
    fills = [D_SEQ, WHITE, WHITE, WHITE, WHITE, WHITE, WHITE, WHITE, WHITE, D_REL, D_REL, WHITE]
    for i, values in enumerate(rows):
        colors = [seq_color()] + [INK] * 11
        paint_data_row(table, 2 + i, values, fills, colors, row_h)
    for r in range(2):
        row_height(table.rows[r], 0.52)
        mark_header(table.rows[r])
    apply_widths(table, widths)
    return table


def make_insp_table(doc, rows, widths, row_h=0.70):
    table = new_table(doc, 2 + len(rows), 12)
    merge(table, 0, 0, 1, 0)
    merge(table, 0, 1, 1, 1)
    merge(table, 0, 2, 1, 2)
    merge(table, 0, 3, 0, 4)
    merge(table, 0, 5, 0, 9)
    merge(table, 0, 10, 1, 10)
    merge(table, 0, 11, 1, 11)
    header_cell(table, 0, 0, "序号", H_NORMAL)
    header_cell(table, 0, 1, "内管编号", H_NORMAL)
    header_cell(table, 0, 2, "检验时间", H_NORMAL)
    header_cell(table, 0, 3, "与校准的关系", H_REL, GOLD)
    header_cell(table, 0, 5, "误差", H_NORMAL)
    header_cell(table, 0, 10, "结论", H_NORMAL)
    header_cell(table, 0, 11, "记录人", H_NORMAL)
    header_cell(table, 1, 3, "对应校准序号", H_REL, GOLD)
    header_cell(table, 1, 4, "检验性质", H_REL, GOLD)
    for col, text in enumerate(("50 psi", "100 psi", "150 psi", "200 psi", "250 psi"), start=5):
        header_cell(table, 1, col, text, H_UP)
    fills = [D_SEQ, WHITE, WHITE, D_REL, D_REL, WHITE, WHITE, WHITE, WHITE, WHITE, WHITE, WHITE]
    for i, values in enumerate(rows):
        colors = [seq_color()] + [INK] * 11
        colors[10] = conclusion_color(values[10])
        paint_data_row(table, 2 + i, values, fills, colors, row_h)
    for r in range(2):
        row_height(table.rows[r], 0.52)
        mark_header(table.rows[r])
    apply_widths(table, widths)
    return table


def make_overview(doc, rows, widths, row_h=0.62):
    headers = ["顺序", "时间", "类别", "序号", "关联关系", "结论"]
    table = new_table(doc, 1 + len(rows), 6)
    fills_h = [H_NORMAL, H_NORMAL, H_NORMAL, H_NORMAL, H_REL, H_NORMAL]
    colors_h = [NAVY, NAVY, NAVY, NAVY, GOLD, NAVY]
    for c, text in enumerate(headers):
        header_cell(table, 0, c, text, fills_h[c], colors_h[c])
    data_fills = [D_SEQ, WHITE, WHITE, D_SEQ, D_REL, WHITE]
    for i, values in enumerate(rows):
        colors = [seq_color(), INK, INK, seq_color(), INK, conclusion_color(values[5])]
        paint_data_row(table, 1 + i, values, data_fills, colors, row_h)
    row_height(table.rows[0], 0.55)
    mark_header(table.rows[0])
    apply_widths(table, widths)
    return table


def make_cal_extra(doc, rows, widths, row_h=0.66):
    table = new_table(doc, 2 + len(rows), 13)
    merge(table, 0, 0, 1, 0)
    merge(table, 0, 1, 1, 1)
    merge(table, 0, 2, 1, 2)
    merge(table, 0, 3, 1, 3)
    merge(table, 0, 4, 0, 9)
    merge(table, 0, 10, 0, 11)
    merge(table, 0, 12, 1, 12)
    labels = {0: "序号", 1: "内管编号", 2: "环节", 3: "校准时间", 12: "记录人"}
    for col, text in labels.items():
        header_cell(table, 0, col, text, H_NORMAL)
    header_cell(table, 0, 4, "校准系数", H_NORMAL)
    header_cell(table, 0, 10, "与检验的关系", H_REL, GOLD)
    for col, text, fill in (
        (4, "上k", H_UP),
        (5, "上b", H_UP),
        (6, "上R", H_UP),
        (7, "下k", H_DN),
        (8, "下b", H_DN),
        (9, "下R", H_DN),
        (10, "校准性质", H_REL),
        (11, "依据检验序号", H_REL),
    ):
        header_cell(table, 1, col, text, fill, GOLD if col >= 10 else NAVY)
    fills = [D_SEQ, WHITE, WHITE, WHITE, WHITE, WHITE, WHITE, WHITE, WHITE, WHITE, D_REL, D_REL, WHITE]
    for i, values in enumerate(rows):
        colors = [seq_color()] + [INK] * 12
        paint_data_row(table, 2 + i, values, fills, colors, row_h)
    for r in range(2):
        row_height(table.rows[r], 0.50)
        mark_header(table.rows[r])
    apply_widths(table, widths)
    return table


def make_insp_extra(doc, rows, widths, row_h=0.66):
    table = new_table(doc, 2 + len(rows), 13)
    merge(table, 0, 0, 1, 0)
    merge(table, 0, 1, 1, 1)
    merge(table, 0, 2, 1, 2)
    merge(table, 0, 3, 1, 3)
    merge(table, 0, 4, 0, 5)
    merge(table, 0, 6, 0, 10)
    merge(table, 0, 11, 1, 11)
    merge(table, 0, 12, 1, 12)
    for col, text in ((0, "序号"), (1, "内管编号"), (2, "环节"), (3, "检验时间"), (11, "结论"), (12, "记录人")):
        header_cell(table, 0, col, text, H_NORMAL)
    header_cell(table, 0, 4, "与校准的关系", H_REL, GOLD)
    header_cell(table, 0, 6, "误差", H_NORMAL)
    header_cell(table, 1, 4, "对应校准序号", H_REL, GOLD)
    header_cell(table, 1, 5, "检验性质", H_REL, GOLD)
    for col, text in enumerate(("50 psi", "100 psi", "150 psi", "200 psi", "250 psi"), start=6):
        header_cell(table, 1, col, text, H_UP)
    fills = [D_SEQ, WHITE, WHITE, WHITE, D_REL, D_REL, WHITE, WHITE, WHITE, WHITE, WHITE, WHITE, WHITE]
    for i, values in enumerate(rows):
        colors = [seq_color()] + [INK] * 12
        colors[11] = conclusion_color(values[11])
        paint_data_row(table, 2 + i, values, fills, colors, row_h)
    for r in range(2):
        row_height(table.rows[r], 0.50)
        mark_header(table.rows[r])
    apply_widths(table, widths)
    return table


def simple_table(doc, headers, data, widths, header_fill=NAVY, font=10, row_h=0.62, wraps=False):
    table = new_table(doc, 1 + len(data), len(headers))
    for c, text in enumerate(headers):
        put(
            table.cell(0, c),
            text,
            size=font,
            bold=True,
            color=WHITE,
            align="center",
            fill=header_fill,
            east="微软雅黑",
            pad=(40, 40, 50, 50),
        )
    for r, row in enumerate(data):
        for c, value in enumerate(row):
            is_label = c == 0
            put(
                table.cell(r + 1, c),
                value,
                size=font,
                bold=is_label,
                color=NAVY if is_label else INK,
                align="center" if not wraps or c == 0 else "left",
                fill=D_LABEL if is_label else WHITE,
                pad=(40, 40, 60, 60),
            )
        row_height(table.rows[r + 1], row_h)
    row_height(table.rows[0], 0.62)
    mark_header(table.rows[0])
    apply_widths(table, widths)
    return table


def checked(flag: bool) -> str:
    return "☑" if flag else "☐"


def empty_cal(seq: str, tube: str = "") -> list[str]:
    return [seq, tube, "", "", "", "", "", "", "", "", "", ""]


def empty_insp(seq: str, tube: str = "") -> list[str]:
    return [seq, tube, "", "", "", "", "", "", "", "", "", ""]


def empty_ov(n: int) -> list[str]:
    return [str(n), "", "", "", "", ""]


def pad(filled: list[list[str]], n: int, factory) -> list[list[str]]:
    rows = list(filled)
    while len(rows) < n:
        rows.append(factory(len(rows) + 1))
    return rows[:n]


def _label(cell, text):
    put(cell, text, size=8, bold=True, color=NAVY, fill=D_LABEL, pad=(20, 20, 36, 36))


def identity_block_v2(doc, ctx: dict):
    """上下两张表，列宽各自适配，避免套次和「上 / 下」挤在同一套列里。"""
    unit = ctx.get("unit")
    meaning = ctx.get("meaning")
    other = ctx.get("meaning_other", "")
    tube_fill = EXAMPLE if ctx.get("example") else WHITE
    top = new_table(doc, 1, 8)
    _label(top.cell(0, 0), "内管编号")
    put(
        top.cell(0, 1),
        ctx.get("tube", ""),
        size=12,
        bold=True,
        color=EXAMPLE_INK if ctx.get("example") else INK,
        fill=tube_fill,
        pad=(12, 12, 46, 36),
    )
    _label(top.cell(0, 2), "产品型号")
    put(top.cell(0, 3), ctx.get("model", ""), size=8.5, fill=WHITE, pad=(12, 12, 36, 36))
    _label(top.cell(0, 4), "生产批次")
    put(top.cell(0, 5), ctx.get("batch", ""), size=8.5, fill=WHITE, pad=(12, 12, 36, 36))
    _label(top.cell(0, 6), "套次")
    put(top.cell(0, 7), ctx.get("set_no", ""), size=10, bold=True, color=NAVY, fill=WHITE)
    top_w = [1.90, 7.40, 1.90, 4.70, 1.90, 6.20, 1.40, 2.20]
    check_sum(top_w, LW, "表头上")
    apply_widths(top, top_w)
    row_height(top.rows[0], 0.68)

    bottom = new_table(doc, 1, 6)
    _label(bottom.cell(0, 0), "误差单位")
    put(
        bottom.cell(0, 1),
        f"{checked(unit == 'psi')} psi      {checked(unit == 'fs')} %FS      {checked(unit == 'other')} 其他",
        size=8,
        align="left",
        fill=WHITE,
        pad=(12, 12, 50, 30),
    )
    _label(bottom.cell(0, 2), "允差")
    put(
        bottom.cell(0, 3),
        ctx.get("tolerance", ""),
        size=9,
        bold=bool(ctx.get("tolerance")),
        fill=WHITE,
    )
    _label(bottom.cell(0, 4), "上 / 下")
    put(
        bottom.cell(0, 5),
        f"{checked(meaning == 'updown')} 上行 / 下行      {checked(meaning == 'other')} 其他 {other}",
        size=8,
        align="left",
        fill=WHITE,
        pad=(12, 12, 46, 30),
    )
    bot_w = [1.90, 8.60, 1.50, 3.40, 1.70, 10.50]
    check_sum(bot_w, LW, "表头下")
    apply_widths(bottom, bot_w)
    row_height(bottom.rows[0], 0.60)


def summary_table(doc, ctx: dict):
    s = ctx.get("summary") or {}
    rows_spec = [
        [("生产有效校准", s.get("p_cal", "")), ("生产有效检验", s.get("p_insp", "")), ("生产结论", s.get("p_result", ""))],
        [("质量有效校准", s.get("q_cal", "")), ("质量有效检验", s.get("q_insp", "")), ("质量结论", s.get("q_result", ""))],
        [("最终采用校准", s.get("final_cal", "")), ("最终依据检验", s.get("final_insp", "")), ("关闭日期", s.get("date", ""))],
        [("生产记录人", s.get("p_by", "")), ("质量记录人", s.get("q_by", "")), ("备注", s.get("note", ""))],
    ]
    table = new_table(doc, 4, 6)
    widths = [3.00, 6.20, 3.00, 6.20, 2.40, 6.80]
    check_sum(widths, LW, "结论")
    for r, pairs in enumerate(rows_spec):
        for i, (label, value) in enumerate(pairs):
            put(table.cell(r, i * 2), label, size=8, bold=True, color=NAVY, fill=D_LABEL, pad=(22, 22, 30, 30))
            color = conclusion_color(value) if "结论" in label else INK
            bold = "最终" in label or "结论" in label
            put(
                table.cell(r, i * 2 + 1),
                value,
                size=9,
                bold=bold and bool(value),
                color=color,
                fill=CREAM if "最终" in label else WHITE,
                pad=(22, 22, 40, 40),
            )
        row_height(table.rows[r], 0.64)
    apply_widths(table, widths)
    return table


def configure_section(section, landscape: bool) -> None:
    if landscape:
        section.orientation = WD_ORIENT.LANDSCAPE
        section.page_width = Mm(297)
        section.page_height = Mm(210)
        section.top_margin = Mm(8)
        section.bottom_margin = Mm(10)
        section.left_margin = Mm(10)
        section.right_margin = Mm(10)
    else:
        section.orientation = WD_ORIENT.PORTRAIT
        section.page_width = Mm(210)
        section.page_height = Mm(297)
        section.top_margin = Mm(14)
        section.bottom_margin = Mm(13)
        section.left_margin = Mm(15)
        section.right_margin = Mm(15)
    section.header_distance = Mm(4)
    section.footer_distance = Mm(4)
    section.different_first_page_header_footer = False
    section.header.is_linked_to_previous = False
    section.footer.is_linked_to_previous = False
    hp = section.header.paragraphs[0]
    hp.text = ""
    hp.paragraph_format.space_before = Pt(0)
    hp.paragraph_format.space_after = Pt(0)


def add_page_field(paragraph) -> None:
    run_b = paragraph.add_run()
    set_font(run_b, 8, color="6B7280")
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    run_b._r.append(begin)
    run_i = paragraph.add_run()
    set_font(run_i, 8, color="6B7280")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    run_i._r.append(instr)
    run_e = paragraph.add_run()
    set_font(run_e, 8, color="6B7280")
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    run_e._r.append(end)


def add_footer(section, note: str) -> None:
    p = section.footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    left = p.add_run(note + "    第 ")
    set_font(left, 8, color="6B7280")
    add_page_field(p)
    right = p.add_run(" 页")
    set_font(right, 8, color="6B7280")


def setup_styles(doc: Document) -> None:
    style = doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(10.5)
    style.font.color.rgb = RGBColor.from_string(INK)
    rPr = style.element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:ascii"), "Calibri")
    rFonts.set(qn("w:hAnsi"), "Calibri")
    rFonts.set(qn("w:eastAsia"), "宋体")
    lang = rPr.find(qn("w:lang"))
    if lang is None:
        lang = OxmlElement("w:lang")
        rPr.append(lang)
    lang.set(qn("w:val"), "en-US")
    lang.set(qn("w:eastAsia"), "zh-CN")
    pf = style.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = 1.08


def enable_update_fields(doc: Document) -> None:
    settings = doc.settings.element
    node = OxmlElement("w:updateFields")
    node.set(qn("w:val"), "true")
    settings.append(node)


def drop_first_empty(doc: Document) -> None:
    body = doc.element.body
    first = body[0]
    if first.tag == qn("w:p") and not first.text and first.find(qn("w:r")) is None:
        # 保留含分页或绘图的段落；初始空段删掉，避免标题上方留白
        if first.find(qn("w:sectPr")) is None:
            body.remove(first)


# ---------- 示例与空白数据 ----------

def example_ctx() -> dict:
    tube = "示例-001"
    cals = [
        ["P1", tube, "2026-12-17 08:12", "1.0042", "-0.21", "0.9996", "0.9985", "0.17", "0.9994", "首校", "—", "示例"],
        ["P2", tube, "2026-12-17 08:40", "1.0012", "-0.06", "0.9999", "1.0004", "0.04", "0.9998", "重校", "PI1", "示例"],
    ]
    insps = [
        ["PI1", tube, "2026-12-17 08:25", "P1", "首检", "0.4", "0.6", "-0.5", "1.6", "0.8", "不合格", "示例"],
        ["PI2", tube, "2026-12-17 08:52", "P2", "首检", "0.2", "-0.3", "0.1", "0.4", "-0.2", "合格", "示例"],
    ]
    q_insps = [
        ["QI1", tube, "2026-12-17 10:05", "P2", "复核", "0.3", "0.4", "0.2", "0.5", "1.3", "不合格", "示例"],
        ["QI2", tube, "2026-12-17 10:48", "Q1", "首检", "0.1", "-0.1", "0.2", "0.0", "0.3", "合格", "示例"],
    ]
    q_cals = [
        ["Q1", tube, "2026-12-17 10:30", "1.0006", "-0.02", "0.9999", "1.0002", "0.01", "0.9999", "重校", "QI1", "示例"],
    ]
    overview = [
        ["1", "2026-12-17 08:12", "生产校准", "P1", "首校", "—"],
        ["2", "2026-12-17 08:25", "生产检验", "PI1", "对应校准 P1", "不合格（200 psi 超差）"],
        ["3", "2026-12-17 08:40", "生产校准", "P2", "依据检验 PI1 重校", "—"],
        ["4", "2026-12-17 08:52", "生产检验", "PI2", "对应校准 P2", "合格"],
        ["5", "2026-12-17 10:05", "质量检验", "QI1", "复核生产校准 P2", "不合格（250 psi 超差）"],
        ["6", "2026-12-17 10:30", "质量校准", "Q1", "依据检验 QI1 重校", "—"],
        ["7", "2026-12-17 10:48", "质量检验", "QI2", "对应校准 Q1", "合格"],
    ]
    return {
        "example": True,
        "tube": tube,
        "model": "示例型号",
        "batch": "示例批次",
        "set_no": "示例",
        "unit": "psi",
        "meaning": "updown",
        "meaning_other": "",
        "tolerance": "±1.0 psi",
        "handover": "P2",
        "cals": cals,
        "insps": insps,
        "q_cals": q_cals,
        "q_insps": q_insps,
        "overview": overview,
        "summary": {
            "p_cal": "P2",
            "p_insp": "PI2",
            "p_result": "合格",
            "q_cal": "Q1",
            "q_insp": "QI2",
            "q_result": "合格",
            "final_cal": "Q1",
            "final_insp": "QI2",
            "date": "2026-12-17",
            "p_by": "示例",
            "q_by": "示例",
            "note": "P1 保留备查",
        },
    }


def blank_ctx(set_no: str) -> dict:
    return {
        "example": False,
        "tube": "",
        "model": "",
        "batch": "",
        "set_no": set_no,
        "unit": "",
        "meaning": "",
        "meaning_other": "",
        "tolerance": "",
        "handover": "",
        "cals": [],
        "insps": [],
        "q_cals": [],
        "q_insps": [],
        "overview": [],
        "summary": {},
    }


def build_production(doc, ctx: dict) -> None:
    title = "填写示例  ·  生产记录" if ctx.get("example") else "生产记录"
    right = "不能作为正式记录" if ctx.get("example") else f"套次  {ctx.get('set_no', '')}"
    two_band(doc, title, right, NAVY, LW, 18.6)
    spacer(doc, 2)
    identity_block_v2(doc, ctx)
    spacer(doc, 3)
    if ctx.get("example"):
        note_bar(
            doc,
            "示例读法：PI1 对应 P1。200 psi 误差 1.6，超出本例允差 ±1.0 psi，结论不合格，所以 P2 依据 PI1 重校。"
            "PI2 对应 P2，结论合格。生产有效校准是 P2，生产有效检验是 PI2。P1 保留，不再作为有效系数。"
            "允差、系数和误差都只为说明填法。",
            LW,
            fill=EXAMPLE,
            color=EXAMPLE_INK,
            size=8,
        )
    else:
        note_bar(
            doc,
            "橙色列用来标明关系。该环节第一次校准：「校准性质」填首校，「依据检验序号」填「—」。"
            "因检验不合格而再次校准：填重校，并写上那一次检验的序号。每次检验都填写「对应校准序号」。"
            "记完一笔，到本套「关系一览」页按时间追加一行。",
            LW,
        )
    spacer(doc, 2)
    band(doc, "1    生产校准          校准时间，上k、上b、上R、下k、下b、下R，内管编号", NAVY, LW, 10)
    spacer(doc, 1)
    cals = pad(ctx["cals"], N_CAL, lambda i: empty_cal(f"P{i}"))
    make_cal_table(doc, cals, W_CAL, 0.62)
    spacer(doc, 2)
    band(doc, "2    生产检验          检验时间，50、100、150、200、250 psi 的误差，内管编号", "245B8A", LW, 10)
    spacer(doc, 1)
    insps = pad(ctx["insps"], N_INSP, lambda i: empty_insp(f"PI{i}"))
    make_insp_table(doc, insps, W_INSP, 0.60)
    spacer(doc, 2)
    handover = new_table(doc, 1, 3)
    put(
        handover.cell(0, 0),
        "移交质量的生产有效校准序号",
        size=8,
        bold=True,
        color=NAVY,
        fill=D_LABEL,
        align="center",
        pad=(30, 30, 40, 40),
    )
    put(
        handover.cell(0, 1),
        ctx.get("handover", ""),
        size=12,
        bold=True,
        color=NAVY,
        fill=CREAM,
        pad=(20, 20, 40, 40),
    )
    put(
        handover.cell(0, 2),
        "质量复核时，「对应校准序号」填此号，检验性质填「复核」。",
        size=8,
        color=GOLD,
        align="left",
        fill=CREAM,
        pad=(30, 30, 60, 50),
    )
    apply_widths(handover, [5.60, 3.20, 18.80])
    row_height(handover.rows[0], 0.72)


def build_quality(doc, ctx: dict) -> None:
    title = "填写示例  ·  质量记录" if ctx.get("example") else "质量记录"
    right = "不能作为正式记录" if ctx.get("example") else f"套次  {ctx.get('set_no', '')}"
    two_band(doc, title, right, GREEN, LW, 18.6)
    spacer(doc, 2)
    identity_block_v2(doc, ctx)
    spacer(doc, 3)
    if ctx.get("example"):
        note_bar(
            doc,
            "示例读法：QI1 复核生产校准 P2，此时还没有质量校准。250 psi 误差 1.3，超出允差，结论不合格，所以 Q1 依据 QI1 重校。"
            "QI2 仍写在本页检验表，对应 Q1，结论合格。生产记录保留，生产有效校准仍是 P2。",
            LW,
            fill=EXAMPLE,
            color=EXAMPLE_INK,
            size=8,
        )
    else:
        note_bar(
            doc,
            "先写质量检验。复核生产结果时，对应校准序号填生产页移交的序号，检验性质填「复核」。"
            "需要重新校准时写入第 4 节；校准之后的再次检验仍写入第 3 节，对应新的质量校准，检验性质填「首检」。"
            "没有重新校准时再次检验，检验性质填「复检」。每记一笔，同步写入本套「关系一览」。",
            LW,
            fill="E8F5EF",
            color=GREEN,
        )
    spacer(doc, 3)
    band(doc, "3    质量检验          检验时间，50、100、150、200、250 psi 的误差，内管编号", GREEN, LW, 10)
    spacer(doc, 1)
    q_insps = pad(ctx["q_insps"], N_QI, lambda i: empty_insp(f"QI{i}"))
    make_insp_table(doc, q_insps, W_INSP, 0.68)
    spacer(doc, 3)
    band(doc, "4    质量校准          校准时间，上k、上b、上R、下k、下b、下R，内管编号", "1F7A5A", LW, 10)
    spacer(doc, 1)
    q_cals = pad(ctx["q_cals"], N_Q, lambda i: empty_cal(f"Q{i}"))
    make_cal_table(doc, q_cals, W_CAL, 0.68)


def build_relation(doc, ctx: dict) -> None:
    title = "填写示例  ·  关系一览" if ctx.get("example") else "关系一览"
    right = "不能作为正式记录" if ctx.get("example") else f"套次  {ctx.get('set_no', '')}"
    two_band(doc, title, right, GOLD, LW, 18.6)
    spacer(doc, 2)
    identity_block_v2(doc, ctx)
    spacer(doc, 2)
    if ctx.get("example"):
        note_bar(
            doc,
            "按时间往下读：每一次检验都写着它对应的校准，每一次重校都写着它依据的检验。"
            "本例最终采用校准是 Q1，最终依据检验是 QI2。QI2 对应 Q1，并且结论合格。",
            LW,
            fill=EXAMPLE,
            color=EXAMPLE_INK,
            size=8,
        )
    else:
        note_bar(
            doc,
            "每发生一笔校准或检验，按时间追加一行。关联关系与橙色列一致，例如「首校」「对应校准 P2」「依据检验 PI1 重校」「复核生产校准 P2」。"
            "写完后填写下方有效序号。关系一览与各页橙色列保持一致。",
            LW,
        )
    spacer(doc, 2)
    band(doc, "5    校准与检验关系一览", GOLD, LW, 10)
    spacer(doc, 1)
    overview = pad(ctx["overview"], N_OV, empty_ov)
    make_overview(doc, overview, W_OV, 0.60)
    spacer(doc, 2)
    summary_table(doc, ctx)
    spacer(doc, 1)
    add_text(
        doc,
        "最终采用校准：做过质量校准时，取最后一次质量校准；只做复核、没有质量校准时，取被复核的那次生产校准。最终依据检验对应该校准，并且结论为合格。",
        size=8,
        color=MUTED,
        before=1,
        after=0,
    )


def build_continuation(doc) -> None:
    two_band(doc, "续表", "序号接着该内管已用编号编写，不从 P1 重新开始", "334155", LW, 8.0)
    spacer(doc, 2)
    ident = new_table(doc, 1, 6)
    for col, text in ((0, "内管编号"), (2, "套次"), (4, "所续记录")):
        put(ident.cell(0, col), text, size=8, bold=True, color=NAVY, fill=D_LABEL)
    for col in (1, 3, 5):
        put(ident.cell(0, col), "", size=10, fill=WHITE)
    apply_widths(ident, [2.00, 8.20, 1.80, 3.40, 2.40, 9.80])
    row_height(ident.rows[0], 0.72)
    spacer(doc, 2)
    note_bar(
        doc,
        "行数不够时复制本页。环节填「生产」或「质量」。橙色列规则与前面相同："
        "重校填写依据检验序号，检验填写对应校准序号。新的一笔同时追加到关系一览。",
        LW,
    )
    spacer(doc, 2)
    band(doc, "校准追加", NAVY, LW, 10)
    spacer(doc, 1)
    make_cal_extra(doc, [[""] * 13 for _ in range(N_X_CAL)], W_CAL_X, 0.64)
    spacer(doc, 2)
    band(doc, "检验追加", "245B8A", LW, 10)
    spacer(doc, 1)
    make_insp_extra(doc, [[""] * 13 for _ in range(N_X_INSP)], W_INSP_X, 0.64)
    spacer(doc, 2)
    band(doc, "关系一览追加", GOLD, LW, 10)
    spacer(doc, 1)
    make_overview(doc, [["", "", "", "", "", ""] for _ in range(N_X_OV)], W_OV, 0.60)


def build_cover(doc: Document) -> None:
    band(doc, "压力校准与检验记录", NAVY, PW, 22, height=1.20)
    add_text(
        doc,
        "用于产线生产和检验。同一内管可以校准多次、检验多次；每一次检验标明对应哪一次校准，每一次再次校准标明依据哪一次检验。",
        size=10.5,
        before=6,
        after=4,
    )

    meta = new_table(doc, 2, 4)
    for r, (l1, v1, l2, v2) in enumerate(
        (("表格编号", "", "产品名称", ""), ("产品型号", "", "生产批次", ""))
    ):
        put(meta.cell(r, 0), l1, size=9, bold=True, color=NAVY, fill=D_LABEL, align="center")
        put(meta.cell(r, 1), v1, size=9, align="left", fill=WHITE, pad=(36, 36, 70, 50))
        put(meta.cell(r, 2), l2, size=9, bold=True, color=NAVY, fill=D_LABEL, align="center")
        put(meta.cell(r, 3), v2, size=9, align="left", fill=WHITE, pad=(36, 36, 70, 50))
        row_height(meta.rows[r], 0.70)
    apply_widths(meta, [2.50, 6.50, 2.50, 6.50])
    spacer(doc, 1)
    meta2 = new_table(doc, 2, 4)
    meta2_rows = (
        ("误差单位", "☐ psi      ☐ %FS      ☐ 其他", "允差", ""),
        ("上 / 下", "☐ 上行/下行（升压/降压）      ☐ 其他", "填表日期", ""),
    )
    for r, (l1, v1, l2, v2) in enumerate(meta2_rows):
        put(meta2.cell(r, 0), l1, size=9, bold=True, color=NAVY, fill=D_LABEL, align="center")
        put(meta2.cell(r, 1), v1, size=9, align="left", fill=WHITE, pad=(36, 36, 70, 50))
        put(meta2.cell(r, 2), l2, size=9, bold=True, color=NAVY, fill=D_LABEL, align="center")
        put(meta2.cell(r, 3), v2, size=9, align="left", fill=WHITE, pad=(36, 36, 70, 50))
        row_height(meta2.rows[r], 0.70)
    apply_widths(meta2, [2.50, 8.20, 2.50, 4.80])
    add_text(
        doc,
        "k、b 为拟合系数，R 为相关系数。误差保留正负号。误差单位、允差，以及「上」「下」的含义，按工艺文件填写，同一内管前后保持一致。各记录页表头与本页一致。",
        size=9,
        color=MUTED,
        before=4,
        after=2,
    )

    heading(doc, "一、记录内容")
    simple_table(
        doc,
        ["环节", "记录", "填写内容"],
        [
            ["生产", "生产校准", "校准时间；上k、上b、上R、下k、下b、下R；内管编号"],
            ["生产", "生产检验", "检验时间；50、100、150、200、250 psi 的误差；内管编号"],
            ["质量", "质量检验", "检验时间；50、100、150、200、250 psi 的误差；内管编号"],
            ["质量", "质量校准", "校准时间；上k、上b、上R、下k、下b、下R；内管编号"],
        ],
        [2.00, 2.80, 13.20],
        font=10,
        row_h=0.62,
        wraps=True,
    )

    heading(doc, "二、用序号标明关系")
    add_text(
        doc,
        "序号在同一内管编号内连续使用，互不重复。预印序号是预留号；没有发生的行，其余格子留空。",
        size=10.5,
        before=1,
        after=3,
    )
    simple_table(
        doc,
        ["序号", "代表"],
        [
            ["P1、P2、P3…", "第 1、2、3… 次生产校准"],
            ["PI1、PI2、PI3…", "第 1、2、3… 次生产检验"],
            ["Q1、Q2、Q3…", "第 1、2、3… 次质量校准"],
            ["QI1、QI2、QI3…", "第 1、2、3… 次质量检验"],
        ],
        [4.60, 13.40],
        font=10,
        row_h=0.55,
        wraps=True,
    )
    add_text(doc, "一次校准可以对应多次检验。一次检验对应一次校准。", size=10.5, before=6, after=1)
    add_text(
        doc,
        "质量检验可以对应生产校准（复核生产结果），也可以对应质量校准（质量校准之后的检验）。",
        size=10.5,
        before=0,
        after=3,
    )
    simple_table(
        doc,
        ["填写", "什么时候用"],
        [
            ["首校", "这一环节的第一次校准。依据检验序号填「—」。"],
            ["重校", "因某次检验不合格而再次校准。依据检验序号填那一次检验，如 PI1、QI1。"],
            ["首检", "这一次校准之后的第一次检验。对应校准序号填这一次校准。"],
            ["复检", "没有重新校准，对同一次校准再次检验。对应校准序号仍填那一次校准。"],
            ["复核", "质量检验直接对应某一次生产校准，用来确认生产结果。"],
        ],
        [2.20, 15.80],
        header_fill=GOLD,
        font=10,
        row_h=0.52,
        wraps=True,
    )

    add_text(doc, "关系示例（完整表格见后页，数字只说明填法）", size=10.5, bold=True, color=GOLD, before=8, after=3, keep=True)
    chain = new_table(doc, 2, 1)
    put(
        chain.cell(0, 0),
        "P1（首校）  →  PI1（对应 P1，不合格）  →  P2（依据 PI1 重校）  →  PI2（对应 P2，合格）\n"
        "→  QI1（复核 P2，不合格）  →  Q1（依据 QI1 重校）  →  QI2（对应 Q1，合格）",
        size=10,
        bold=True,
        color="7A4E00",
        align="left",
        fill=CREAM,
        pad=(60, 60, 90, 80),
    )
    put(
        chain.cell(1, 0),
        "此例：生产有效校准 P2，生产有效检验 PI2。质量有效校准 Q1，质量有效检验 QI2。最终采用校准 Q1，最终依据检验 QI2。",
        size=9,
        color=INK,
        align="left",
        fill="FFFCF6",
        pad=(40, 50, 90, 80),
    )
    apply_widths(chain, [PW])
    row_height(chain.rows[0], 0.95)
    row_height(chain.rows[1], 0.62)

    heading(doc, "三、哪一次有效")
    simple_table(
        doc,
        ["项目", "怎么取"],
        [
            ["生产有效校准", "该内管最后一次生产校准。更早的生产校准保留，有效系数改为这一次。"],
            ["生产有效检验", "对应生产有效校准，结论为合格，并且时间最晚的那一次生产检验。"],
            ["质量有效校准", "该内管最后一次质量校准。没有做过质量校准，填「无」。"],
            ["质量有效检验", "做过质量校准：对应该校准且合格的最晚一次质量检验。只做复核：对应所复核的生产校准，且合格的最晚一次质量检验。"],
            ["最终采用校准", "质量有效校准不是「无」时，取质量有效校准；否则取质量复核所对应的生产校准。"],
            ["最终依据检验", "对应最终采用校准，并且结论为合格的那一次检验。放行以这一对记录为准。"],
        ],
        [3.40, 14.60],
        font=9.5,
        row_h=0.58,
        wraps=True,
    )
    add_text(
        doc,
        "某次检验的结论，只对它写明的那一次校准有效。新的校准不涂改旧记录。",
        size=10.5,
        before=4,
        after=2,
    )

    heading(doc, "四、填写约定")
    for line in (
        "时间写到分钟，例如 2026-12-17 08:12。内管编号在表头和每一行都填写。",
        "每发生一笔校准或检验，就在「关系一览」按时间追加一行。关联关系与橙色列一致，例如「对应校准 P2」「依据检验 PI1 重校」「复核生产校准 P2」。",
        "结论填「合格」或「不合格」。可以在关系一览的结论中写明超差点，例如「不合格（200 psi 超差）」。",
        "行数不够时使用最后的续表。续表序号接着该内管已用编号编写。空白记录共 3 套，每套 3 页，可以整页复制。",
        "后附 1 套填写示例。示例中的允差、系数和误差只说明填法，不能当作正式记录。",
    ):
        add_text(doc, "·  " + line, size=10.5, before=1, after=1, indent=0.2)

    heading(doc, "五、本批内管索引")
    add_text(
        doc,
        "一只内管占一套记录（生产页、质量页、关系页）。下表用于本批检索；最终采用校准、最终依据检验与该内管关系页的结论一致。",
        size=10.5,
        before=1,
        after=3,
    )
    index_rows = [[str(i), "", "", "", "", ""] for i in range(1, 11)]
    simple_table(
        doc,
        ["套次", "内管编号", "最终采用校准", "最终依据检验", "生产结论", "质量结论"],
        index_rows,
        [1.50, 4.10, 3.20, 3.40, 2.90, 2.90],
        font=9,
        row_h=0.58,
    )
    add_text(doc, "本批数量：____________ 只", size=10.5, before=6, after=2)


def build() -> Path:
    for name, widths, total in (
        ("生产/质量校准", W_CAL, LW),
        ("生产/质量检验", W_INSP, LW),
        ("关系一览", W_OV, LW),
        ("续表校准", W_CAL_X, LW),
        ("续表检验", W_INSP_X, LW),
    ):
        check_sum(widths, total, name)

    doc = Document()
    setup_styles(doc)
    drop_first_empty(doc)
    core = doc.core_properties
    core.title = "压力校准与检验记录"
    core.subject = "产线生产与质量的压力校准、检验记录"
    core.category = "质量记录"
    core.author = ""
    core.last_modified_by = ""
    core.comments = "同一内管可多次校准、多次检验。检验填写对应校准序号，重校填写依据检验序号。"

    section = doc.sections[0]
    configure_section(section, landscape=False)
    add_footer(section, "压力校准与检验记录  ·  填写说明")
    build_cover(doc)

    land = doc.add_section(WD_SECTION.NEW_PAGE)
    configure_section(land, landscape=True)
    add_footer(land, "压力校准与检验记录  ·  同一内管的序号连续且不重复")

    build_production(doc, example_ctx())
    start_new_page(doc)
    build_quality(doc, example_ctx())
    start_new_page(doc)
    build_relation(doc, example_ctx())
    for n in ("1", "2", "3"):
        start_new_page(doc)
        build_production(doc, blank_ctx(n))
        start_new_page(doc)
        build_quality(doc, blank_ctx(n))
        start_new_page(doc)
        build_relation(doc, blank_ctx(n))
    start_new_page(doc)
    build_continuation(doc)

    enable_update_fields(doc)
    doc.save(OUT)
    check_saved(OUT)
    return OUT


def check_saved(path: Path) -> None:
    doc = Document(path)
    text = "\n".join(p.text for p in doc.paragraphs)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                text += "\n" + cell.text
    required = [
        "生产校准",
        "生产检验",
        "质量检验",
        "质量校准",
        "上k",
        "上b",
        "上R",
        "下k",
        "下b",
        "下R",
        "50 psi",
        "100 psi",
        "150 psi",
        "200 psi",
        "250 psi",
        "内管编号",
        "对应校准序号",
        "依据检验序号",
        "关系一览",
        "最终采用校准",
        "最终依据检验",
        "复核",
        "首校",
        "重校",
        "示例-001",
    ]
    missing = [item for item in required if item not in text]
    if missing:
        raise SystemExit("文档缺少字段：" + "、".join(missing))


if __name__ == "__main__":
    path = build()
    print(path)
