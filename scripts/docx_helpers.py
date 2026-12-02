# -*- coding: utf-8 -*-
"""Word 排版助手（中文论文口径）。

统一处理宋体、黑色、三线表、表题图题、上标引文，避免每个文档重复写底层 XML。
使用 python-docx，依赖已在本机 python3.12 环境验证。
"""

from __future__ import annotations

import re

from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

FONT_CN = "宋体"
BLACK = RGBColor(0, 0, 0)
CITATION_RE = re.compile(r"\[\d+(?:\s*[-,，]\s*\d+)*\]")


# ---------------------------------------------------------------- 字体与段落

def set_run_font(run, size=None, bold=None, font=FONT_CN, color=BLACK):
    """同时设置西文与中文字体，避免只改 ascii 导致中文回落到默认字体。"""
    run.font.name = font
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rfonts.set(qn(attr), font)
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.font.bold = bold
    if color is not None:
        run.font.color.rgb = color


def set_doc_defaults(doc, size=12, line_spacing=1.5):
    """设置 Normal 样式，作为全文兜底。"""
    style = doc.styles["Normal"]
    style.font.name = FONT_CN
    style.font.size = Pt(size)
    style.font.color.rgb = BLACK
    rpr = style.element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rfonts.set(qn(attr), FONT_CN)
    pf = style.paragraph_format
    pf.line_spacing = line_spacing
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)


def add_body(doc, text="", size=12, indent=True, bold=False, align=None,
             line_spacing=1.5, space_after=0):
    """正文段落，默认首行缩进两字符。支持 [1] 这类引文自动上标。"""
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.line_spacing = line_spacing
    pf.space_after = Pt(space_after)
    if indent:
        pf.first_line_indent = Pt(size * 2)
    if align is not None:
        p.alignment = align
    add_text(p, text, size=size, bold=bold)
    return p


def add_text(paragraph, text, size=12, bold=False):
    """写入文本，把 [1] / [2-4] 形式的引文标记拆成上标 run。"""
    if not text:
        return paragraph
    pos = 0
    for m in CITATION_RE.finditer(text):
        if m.start() > pos:
            r = paragraph.add_run(text[pos:m.start()])
            set_run_font(r, size=size, bold=bold)
        r = paragraph.add_run(m.group(0))
        set_run_font(r, size=size, bold=bold)
        r.font.superscript = True
        pos = m.end()
    if pos < len(text):
        r = paragraph.add_run(text[pos:])
        set_run_font(r, size=size, bold=bold)
    return paragraph


def add_heading_cn(doc, text, level=1, size=None, align=WD_ALIGN_PARAGRAPH.LEFT):
    """中文论文标题。一级 16pt、二级 14pt、三级 12pt，统一宋体加粗黑色。"""
    size = size or {0: 18, 1: 16, 2: 14, 3: 12}.get(level, 12)
    p = doc.add_paragraph()
    p.alignment = align
    pf = p.paragraph_format
    pf.space_before = Pt(12 if level <= 1 else 6)
    pf.space_after = Pt(6)
    pf.line_spacing = 1.5
    r = p.add_run(text)
    set_run_font(r, size=size, bold=True)
    return p


# ---------------------------------------------------------------- 三线表

def _set_table_borders(table):
    tbl = table._tbl
    tblpr = tbl.tblPr
    old = tblpr.find(qn("w:tblBorders"))
    if old is not None:
        tblpr.remove(old)
    borders = OxmlElement("w:tblBorders")
    spec = {"top": 12, "bottom": 12, "left": 0, "right": 0,
            "insideH": 0, "insideV": 0}
    for edge, sz in spec.items():
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single" if sz else "nil")
        if sz:
            el.set(qn("w:sz"), str(sz))
            el.set(qn("w:color"), "000000")
        borders.append(el)
    tblpr.append(borders)


def _set_cell_border(cell, edge="bottom", sz=6):
    tcpr = cell._tc.get_or_add_tcPr()
    borders = tcpr.find(qn("w:tcBorders"))
    if borders is None:
        borders = OxmlElement("w:tcBorders")
        tcpr.append(borders)
    el = OxmlElement(f"w:{edge}")
    el.set(qn("w:val"), "single")
    el.set(qn("w:sz"), str(sz))
    el.set(qn("w:color"), "000000")
    borders.append(el)


def _center_cell(cell):
    cell.vertical_alignment = 1  # WD_CELL_VERTICAL_ALIGNMENT.CENTER
    for p in cell.paragraphs:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.first_line_indent = Pt(0)
        p.paragraph_format.line_spacing = 1.0
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)


def add_table_caption(doc, text, size=10.5):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(3)
    r = p.add_run(text)
    set_run_font(r, size=size, bold=False)
    return p


def add_three_line_table(doc, headers, rows, caption=None, widths=None,
                         size=10.5, align_first_left=False):
    """三线表。白底黑字，表头不加粗，全部单元格水平垂直居中。
    widths 为厘米列表，None 时按列数均分版面宽度。
    """
    if caption:
        add_table_caption(doc, caption)
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = True
    _set_table_borders(table)

    for j, h in enumerate(headers):
        cell = table.cell(0, j)
        cell.text = ""
        p = cell.paragraphs[0]
        r = p.add_run(str(h))
        set_run_font(r, size=size, bold=False)
        _center_cell(cell)
        _set_cell_border(cell, "bottom", 6)

    for i, row in enumerate(rows, start=1):
        for j, val in enumerate(row):
            cell = table.cell(i, j)
            cell.text = ""
            p = cell.paragraphs[0]
            r = p.add_run("" if val is None else str(val))
            set_run_font(r, size=size, bold=False)
            _center_cell(cell)
            if align_first_left and j == 0:
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT

    if widths:
        for j, w in enumerate(widths):
            for row in table.rows:
                row.cells[j].width = Cm(w)
    return table


# ---------------------------------------------------------------- 图

def add_figure(doc, path, caption=None, width_cm=14, size=10.5):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(3)
    p.add_run().add_picture(str(path), width=Cm(width_cm))
    if caption:
        cp = doc.add_paragraph()
        cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        cp.paragraph_format.space_after = Pt(6)
        r = cp.add_run(caption)
        set_run_font(r, size=size, bold=False)


# ---------------------------------------------------------------- 表格数据读取

def table_to_rows(table):
    out = []
    for row in table.rows:
        out.append([c.text.strip() for c in row.cells])
    return out
