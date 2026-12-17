# -*- coding: utf-8 -*-
"""粗略把 pptx 渲染成 png，用于检查排版溢出（不追求像素级还原）。"""
import os, sys
from pptx import Presentation
from pptx.util import Emu
from PIL import Image, ImageDraw, ImageFont
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

def _newest_pptx():
    """默认渲染上一层目录（汇报）里最新的 pptx，跳过 ~$ 临时文件。"""
    import glob
    here = os.path.dirname(os.path.abspath(__file__))
    cand = [f for f in glob.glob(os.path.join(os.path.dirname(here), "*.pptx"))
            if not os.path.basename(f).startswith("~$")]
    return max(cand, key=os.path.getmtime) if cand else None


SRC = os.environ.get("SRC") or _newest_pptx()
if not SRC:
    raise SystemExit("用法: SRC=<pptx 路径> python preview_ppt.py")
OUTDIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "_preview")
os.makedirs(OUTDIR, exist_ok=True)

S = 1.7  # px per pt
FONTS = {
    ("msyh", False): r"C:\Windows\Fonts\msyh.ttc",
    ("msyh", True): r"C:\Windows\Fonts\msyhbd.ttc",
    ("stx", False): r"C:\Windows\Fonts\STXINGKA.TTF",
}
_cache = {}


def font_of(name, size, bold):
    key = (name, size, bold)
    if key in _cache:
        return _cache[key]
    if name and ("行楷" in name or "STX" in name or "Xingkai" in name):
        path = FONTS[("stx", False)]
    else:
        path = FONTS[("msyh", bold)]
    f = ImageFont.truetype(path, max(1, int(round(size * S))))
    _cache[key] = f
    return f


def emu2pt(v):
    return v / 12700.0


def rgb(color):
    try:
        c = color.rgb
        return (c[0], c[1], c[2])
    except Exception:
        return (0, 0, 0)


prs = Presentation(SRC)
Wpx = int(emu2pt(prs.slide_width) * S)
Hpx = int(emu2pt(prs.slide_height) * S)

for idx, slide in enumerate(prs.slides, 1):
    img = Image.new("RGB", (Wpx, Hpx), "white")
    dr = ImageDraw.Draw(img)
    boxes = []

    for sh in slide.shapes:
        x, y = emu2pt(sh.left) * S, emu2pt(sh.top) * S
        w, h = emu2pt(sh.width) * S, emu2pt(sh.height) * S

        if sh.shape_type == 13 or sh.__class__.__name__ == "Picture":  # picture
            try:
                im = Image.open(sh.image.blob and __import__("io").BytesIO(sh.image.blob))
                cl, cr = getattr(sh, "crop_left", 0) or 0, getattr(sh, "crop_right", 0) or 0
                ct, cb = getattr(sh, "crop_top", 0) or 0, getattr(sh, "crop_bottom", 0) or 0
                if any((cl, cr, ct, cb)):
                    iw, ih = im.size
                    im = im.crop((int(iw * cl), int(ih * ct),
                                  int(iw * (1 - cr)), int(ih * (1 - cb))))
                im = im.convert("RGBA").resize((max(1, int(w)), max(1, int(h))))
                img.paste(im, (int(x), int(y)), im)
            except Exception as e:
                dr.rectangle([x, y, x + w, y + h], outline="red")
            continue

        if sh.has_table:
            tbl = sh.table
            cy = y
            for i, row in enumerate(tbl.rows):
                rh = emu2pt(row.height) * S
                cx = x
                for j, col in enumerate(tbl.columns):
                    cw = emu2pt(col.width) * S
                    cell = tbl.cell(i, j)
                    try:
                        fill = rgb(cell.fill.fore_color)
                    except Exception:
                        fill = (255, 255, 255)
                    dr.rectangle([cx, cy, cx + cw, cy + rh], fill=fill)
                    # text
                    tf = cell.text_frame
                    runs = []
                    for p in tf.paragraphs:
                        for r in p.runs:
                            sz = r.font.size.pt if r.font.size else 11
                            runs.append((r.text, sz, bool(r.font.bold),
                                         rgb(r.font.color) if r.font.color and r.font.color.type else (0, 0, 0)))
                    if runs:
                        total_w = sum(sum(font_of("msyh", sz, b).getlength(ch) for ch in t)
                                      for t, sz, b, c in runs)
                        fs = runs[0][1]
                        ty = cy + (rh - fs * S * 1.25) / 2
                        if total_w > cw - 8 * S:
                            # 居中但截断
                            pass
                        tx = cx + (cw - total_w) / 2
                        if tx < cx + 3:
                            tx = cx + 3
                        for t, sz, b, c in runs:
                            dr.text((tx, ty), t, font=font_of("msyh", sz, b), fill=c)
                            tx += font_of("msyh", sz, b).getlength(t)
                    cx += cw
                cy += rh
            continue

        # connector / line
        if sh.shape_type == 20 or sh.__class__.__name__ == "Connector":
            continue

        # autoshape
        def _is_oval(s):
            """add_shape(MSO_SHAPE.OVAL) 的 shape_type 仍是 AUTO_SHAPE，得看 auto_shape_type。"""
            if s.shape_type == 9 or "OVAL" in str(s.shape_type):
                return True
            try:
                return s.auto_shape_type == MSO_SHAPE.OVAL
            except Exception:
                return False

        try:
            if sh.fill.type == 1:  # solid
                fill = rgb(sh.fill.fore_color)
                if _is_oval(sh):
                    dr.ellipse([x, y, x + w, y + h], fill=fill)
                else:
                    dr.rectangle([x, y, x + w, y + h], fill=fill)
            elif sh.fill.type is not None and sh.fill.type != 5:
                pass
        except Exception:
            pass
        try:
            if sh.line.color and sh.line.color.type is not None:
                lc = rgb(sh.line.color)
                lw = max(1, int((sh.line.width.pt if sh.line.width else 1) * S))
                if _is_oval(sh):
                    dr.ellipse([x, y, x + w, y + h], outline=lc, width=lw)
                else:
                    dr.rectangle([x, y, x + w, y + h], outline=lc, width=lw)
        except Exception:
            pass

        # text
        if not sh.has_text_frame:
            continue
        tf = sh.text_frame
        paras = []
        for p in tf.paragraphs:
            items = []
            for r in p.runs:
                sz = r.font.size.pt if r.font.size else 16
                b = bool(r.font.bold)
                it = bool(r.font.italic)
                col = rgb(r.font.color) if (r.font.color and r.font.color.type is not None) else (0, 0, 0)
                nm = r.font.name or "msyh"
                base = r._r.find('{http://schemas.openxmlformats.org/drawingml/2006/main}rPr')
                bl = base.get('baseline') if base is not None else None
                items.append((r.text, sz, b, it, col, nm, bl))
            paras.append((items, p.alignment, p.line_spacing if p.line_spacing else 1.0,
                          p.space_after.pt if p.space_after else 0))

        if not any(items for items, *_ in paras):
            continue

        # layout
        lines = []
        for items, align, ls, sa in paras:
            if not items:
                lines.append(([], align, 16, ls, sa))
                continue
            cur, curw = [], 0.0
            maxw = w - 2
            for t, sz, b, it, col, nm, bl in items:
                f = font_of(nm, sz, b)
                for ch in t:
                    cw = f.getlength(ch)
                    if curw + cw > maxw and cur:
                        lines.append((cur, align, max(s[1] for s in cur), ls, sa))
                        cur, curw = [], 0.0
                    cur.append((ch, sz, b, it, col, nm, bl))
                    curw += cw
            if cur:
                lines.append((cur, align, max(s[1] for s in cur), ls, sa))

        total_h = sum(max(sz for _, sz, *_ in ln[0]) * S * 1.22 * ln[3] + ln[4] * S
                      for ln in lines if ln[0])
        if tf.vertical_anchor == MSO_ANCHOR.MIDDLE:
            ty = y + (h - total_h) / 2
        else:
            ty = y
        for ln in lines:
            if not ln[0]:
                ty += 8 * S
                continue
            items, align, mx, ls, sa = ln
            lw = sum(font_of(nm, sz, b).getlength(ch) for ch, sz, b, it, col, nm, bl in items)
            tx = x
            if align == PP_ALIGN.CENTER:
                tx = x + (w - lw) / 2
            elif align == PP_ALIGN.RIGHT:
                tx = x + w - lw
            lh = mx * S * 1.22 * ls
            for ch, sz, b, it, col, nm, bl in items:
                f = font_of(nm, sz, b)
                dy = 0
                if bl:
                    try:
                        v = int(bl)
                        dy = -v / 100000.0 * sz * S
                    except Exception:
                        dy = 0
                dr.text((tx, ty + dy + (mx - sz) * S * 0.6), ch, font=f, fill=col)
                tx += f.getlength(ch)
            ty += lh + sa * S
        boxes.append((x, y, x + w, y + h, ty))

    img.save(os.path.join(OUTDIR, "s%02d.png" % idx))
print("done", idx)
