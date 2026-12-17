# -*- coding: utf-8 -*-
"""汇报 PPT 的绘图小工具（模板几何 / 配色 / 字体），供 patch 脚本复用。"""
import os
from pptx.util import Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from lxml import etree
from PIL import Image

BASE = os.path.dirname(os.path.abspath(__file__))
WORK = os.path.join(BASE, "_work")

NAVY = RGBColor(0x00, 0x2B, 0x74)
TBLUE = RGBColor(0x1D, 0x56, 0x89)
BLACK = RGBColor(0x00, 0x00, 0x00)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
PANEL = RGBColor(0xF3, 0xF5, 0xF8)
GRAY = RGBColor(0x6B, 0x72, 0x7F)
PURPLE = RGBColor(0x6B, 0x02, 0x61)
LINE = RGBColor(0xC9, 0xD2, 0xE0)

CN = "微软雅黑"
CALLI = "华文行楷"
MATH = "Cambria Math"


def set_ea(run, name):
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:ea", "a:cs"):
        el = rPr.find(qn(tag))
        if el is None:
            el = etree.SubElement(rPr, qn(tag))
        el.set("typeface", name)


def style_run(run, text, size, bold=False, color=BLACK, font=CN, italic=False, baseline=None):
    run.text = text
    f = run.font
    f.size = Pt(size)
    f.bold = bold
    f.italic = italic
    f.name = font
    f.color.rgb = color
    set_ea(run, font)
    if baseline is not None:
        run._r.get_or_add_rPr().set("baseline", str(baseline))


def parse_rich(s):
    """把 'a_{b}c^{d}**e**' 解析成 [(text, mode)]"""
    out, i = [], 0
    while i < len(s):
        if s.startswith("_{", i):
            j = s.index("}", i)
            out.append((s[i + 2:j], "sub"))
            i = j + 1
        elif s.startswith("^{", i):
            j = s.index("}", i)
            out.append((s[i + 2:j], "sup"))
            i = j + 1
        elif s.startswith("**", i):
            j = s.index("**", i + 2)
            out.append((s[i + 2:j], "bold"))
            i = j + 2
        else:
            out.append((s[i], "n"))
            i += 1
    merged = []
    for t, m in out:
        if merged and merged[-1][1] == m:
            merged[-1] = (merged[-1][0] + t, m)
        else:
            merged.append((t, m))
    return merged


def add_text(slide, x, y, w, h, lines, size=16, color=BLACK, bold=False,
             font=CN, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP,
             spacing=1.15, space_after=0, wrap=True, italic=False):
    tb = slide.shapes.add_textbox(Pt(x), Pt(y), Pt(w), Pt(h))
    tf = tb.text_frame
    tf.word_wrap = wrap
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    tf.vertical_anchor = anchor
    if isinstance(lines, str):
        lines = [lines]
    for i, ln in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = spacing
        if space_after:
            p.space_after = Pt(space_after)
        if ln == "":
            r = p.add_run()
            style_run(r, " ", size, bold, color, font)
            continue
        for text, mode in parse_rich(ln):
            r = p.add_run()
            if mode == "sub":
                style_run(r, text, size * 0.72, bold, color, MATH, baseline=-25000)
            elif mode == "sup":
                style_run(r, text, size * 0.72, bold, color, MATH, baseline=30000)
            elif mode == "bold":
                style_run(r, text, size, True, color, font, italic=italic)
            else:
                style_run(r, text, size, bold, color, font, italic=italic)
    return tb


def rect(slide, x, y, w, h, fill=NAVY, line=None, lw=1, shape=MSO_SHAPE.RECTANGLE, radius=None):
    s = slide.shapes.add_shape(shape, Pt(x), Pt(y), Pt(w), Pt(h))
    if fill is None:
        s.fill.background()
    else:
        s.fill.solid()
        s.fill.fore_color.rgb = fill
    if line is None:
        s.line.fill.background()
    else:
        s.line.color.rgb = line
        s.line.width = Pt(lw)
    s.shadow.inherit = False
    if radius is not None and shape == MSO_SHAPE.ROUNDED_RECTANGLE:
        try:
            s.adjustments[0] = radius
        except Exception:
            pass
    return s


def add_line(slide, x1, y1, x2, y2, color=NAVY, lw=1.0):
    from pptx.enum.shapes import MSO_CONNECTOR
    c = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Pt(x1), Pt(y1), Pt(x2), Pt(y2))
    c.line.color.rgb = color
    c.line.width = Pt(lw)
    return c


def label_box(slide, x, y, w, h, text, size=15, fill=NAVY):
    rect(slide, x - 3.5, y + 4.5, w - 4, h - 1, fill=fill)
    s = rect(slide, x, y, w, h, fill=fill)
    tf = s.text_frame
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    style_run(r, text, size, False, WHITE, CN)


def bullets(slide, x, y, w, h, items, size=14.5, gap=8, color=BLACK, spacing=1.15,
            bullet="• ", bullet_color=PURPLE):
    tb = slide.shapes.add_textbox(Pt(x), Pt(y), Pt(w), Pt(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    for i, ln in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.line_spacing = spacing
        p.space_after = Pt(gap)
        r = p.add_run()
        style_run(r, bullet, size, True, bullet_color, CN)
        for text, mode in parse_rich(ln):
            r = p.add_run()
            if mode == "sub":
                style_run(r, text, size * 0.72, False, color, MATH, baseline=-25000)
            elif mode == "sup":
                style_run(r, text, size * 0.72, False, color, MATH, baseline=30000)
            else:
                style_run(r, text, size, mode == "bold", color, CN)
    return tb


def picture(slide, path, x, y, w=None, h=None):
    im = Image.open(path)
    ar = im.height / im.width
    if w is not None and h is None:
        h = w * ar
    elif h is not None and w is None:
        w = h / ar
    return slide.shapes.add_picture(path, Pt(x), Pt(y), Pt(w), Pt(h))


def caption(slide, x, y, w, text, align=PP_ALIGN.CENTER):
    add_text(slide, x, y, w, 16, text, size=10, color=GRAY, align=align, font=CN)


def header(slide, title, subtitle=None):
    """在已有（已清空）的幻灯片上重画模板页眉。"""
    picture(slide, os.path.join(WORK, "book_icon.png"), 25.4, 8.2, w=51.6)
    add_text(slide, 96, 8, 690, 50, title, size=32, bold=True, color=TBLUE,
             anchor=MSO_ANCHOR.MIDDLE)
    rect(slide, 29, 63.4, 904.6, 0.75, fill=NAVY)
    picture(slide, os.path.join(WORK, "logo_small.png"), 793.2, 10.7, w=147.1)
    add_text(slide, 17.6, 507, 140, 26, "忠信笃敬", size=15.9, color=NAVY, font=CALLI)
    if subtitle:
        add_text(slide, 96, 70, 690, 18, subtitle, size=11, color=GRAY)


def stat_tile(slide, x, y, w, h, big, small, big_size=30):
    rect(slide, x, y, w, h, fill=PANEL, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.06)
    add_text(slide, x, y + 8, w, h * 0.55, big, size=big_size, bold=True, color=NAVY,
             align=PP_ALIGN.CENTER, font=CN)
    add_text(slide, x, y + h - 26, w, 20, small, size=11, color=GRAY, align=PP_ALIGN.CENTER)


def table(slide, x, y, w, col_widths, rows, row_h=32, font_size=12,
          header_font=12, header=True, first_col_bold=False):
    nrow, ncol = len(rows), len(rows[0])
    gt = slide.shapes.add_table(nrow, ncol, Pt(x), Pt(y), Pt(w), Pt(row_h * nrow))
    tbl = gt.table
    tbl.first_row = header
    tbl.horz_banding = False
    for j, cw in enumerate(col_widths):
        tbl.columns[j].width = Pt(cw)
    for i in range(nrow):
        tbl.rows[i].height = Pt(row_h)
        for j in range(ncol):
            cell = tbl.cell(i, j)
            cell.margin_left = Pt(6)
            cell.margin_right = Pt(5)
            cell.margin_top = Pt(2)
            cell.margin_bottom = Pt(2)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.fill.solid()
            is_head = header and i == 0
            cell.fill.fore_color.rgb = NAVY if is_head else (PANEL if i % 2 == 0 else WHITE)
            tf = cell.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER if (is_head or j > 0) else PP_ALIGN.LEFT
            for run_text, mode in parse_rich(rows[i][j]):
                r = p.add_run()
                if mode == "sub":
                    style_run(r, run_text, font_size * 0.72, False,
                              WHITE if is_head else BLACK, MATH, baseline=-25000)
                elif mode == "sup":
                    style_run(r, run_text, font_size * 0.72, False,
                              WHITE if is_head else BLACK, MATH, baseline=30000)
                else:
                    style_run(r, run_text, header_font if is_head else font_size,
                              True if (is_head or mode == "bold" or (first_col_bold and j == 0)) else False,
                              WHITE if is_head else BLACK, CN)


def formula_card(slide, x, y, w, h, lines, size=15, spacing=1.55, anchor=MSO_ANCHOR.TOP):
    rect(slide, x, y, w, h, fill=PANEL, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.04)
    tb = slide.shapes.add_textbox(Pt(x + 14), Pt(y + 10), Pt(w - 28), Pt(h - 18))
    tf = tb.text_frame
    tf.vertical_anchor = anchor
    tf.word_wrap = True
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    for i, ln in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.line_spacing = spacing
        for text, mode in parse_rich(ln):
            r = p.add_run()
            if mode == "sub":
                style_run(r, text, size * 0.7, False, BLACK, MATH, baseline=-25000)
            elif mode == "sup":
                style_run(r, text, size * 0.7, False, BLACK, MATH, baseline=30000)
            else:
                style_run(r, text, size, mode == "bold", BLACK, MATH)


def header_step(slide, title, step, total=4, size=32):
    """页眉 + 四段进度条（当前所处步骤高亮）。"""
    picture(slide, os.path.join(WORK, "book_icon.png"), 25.4, 8.2, w=51.6)
    add_text(slide, 96, 8, 690, 50, title, size=size, bold=True, color=TBLUE,
             anchor=MSO_ANCHOR.MIDDLE)
    gap = 8.0
    seg = (904.6 - gap * (total - 1)) / total
    active = {step} if isinstance(step, int) else set(step)
    for i in range(total):
        rect(slide, 29 + i * (seg + gap), 62.2, seg, 3.0,
             fill=NAVY if (i + 1) in active else LINE)
    picture(slide, os.path.join(WORK, "logo_small.png"), 793.2, 10.7, w=147.1)
    add_text(slide, 17.6, 507, 140, 26, "忠信笃敬", size=15.9, color=NAVY, font=CALLI)


def clear_slide(slide):
    spTree = slide.shapes._spTree
    for sp in list(spTree):
        tag = sp.tag.split("}")[-1]
        if tag in ("sp", "pic", "graphicFrame", "grpSp", "cxnSp"):
            spTree.remove(sp)
