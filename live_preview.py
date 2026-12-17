# -*- coding: utf-8 -*-
"""PPT 实时预览（可编辑版）：盯住一个 pptx，一改就用 PowerPoint 导出 PNG，浏览器页面自动刷新；
并且可以直接在网页里改：点选对象 → 改文字 / 拖拽移动 / 拖右下角缩放 / 方向键微调 / 撤销。
所有修改直接写回磁盘上的 pptx（python-pptx），保存后页面自动重渲染。

用法（用带 python-pptx 的 python）：
  python live_preview.py <pptx路径>
  python live_preview.py --dir "<汇报目录>"
  不带参数 = 自动盯 <汇报目录> 下最近修改的 pptx

参数：
  --port 8765     监听端口
  --no-open       不自动打开浏览器
  --interval 0.06 检测文件变化的间隔（秒）
"""
import argparse
import hashlib
import json
import os
import shutil
import subprocess
import sys
import threading
import time
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT_REPORT = os.path.dirname(HERE)          # 汇报\
RUNTIME = os.environ.get("PPT_LIVE_RUNTIME") or os.path.join(HERE, "_live")
RENDERS = os.path.join(RUNTIME, "renders")
VERSIONS_DIR = os.path.join(RUNTIME, "versions")
UNDO_DIR = os.path.join(RUNTIME, "undo")
EXPORT_W, EXPORT_H = 1920, 1080

EXCLUDE_DIRS = {"_scratch", "_preview", "_live", "PPT制作规范", "模板与参考", "__pycache__", "node_modules"}


def _skip_dir(name):
    return (name in EXCLUDE_DIRS or name.startswith("_backup")
            or name.startswith("旧-") or name.startswith("模板") or name.startswith("."))


def _usable_pptx(path):
    fn = os.path.basename(path)
    if not fn.lower().endswith(".pptx"):
        return False
    if fn.startswith("~$") or fn.startswith("_backup") or fn.startswith("_test"):
        return False
    return True


def scan_newest(root):
    """root 下（递归，跳过杂项目录）最近修改的可用 pptx。"""
    best = None
    for dirpath, dirnames, filenames in os.walk(root):
        dirnames[:] = [d for d in dirnames if not _skip_dir(d)]
        for fn in filenames:
            if not _usable_pptx(fn):
                continue
            p = os.path.join(dirpath, fn)
            try:
                mt = os.path.getmtime(p)
            except OSError:
                continue
            if best is None or mt > best[1]:
                best = (p, mt)
    return best[0] if best else None


# ---------------- PowerPoint 导出（常驻 PowerShell 工作进程 + COM） ----------------

class RenderWorker:
    """常驻 PowerShell 渲染进程：PowerPoint COM 只启动一次，之后每页导出只要 ~0.2s。"""

    def __init__(self):
        self.proc = None
        self.q = None
        self.reader = None

    def _start(self):
        import queue
        ps = os.path.join(HERE, "_render_worker.ps1")
        self.proc = subprocess.Popen(
            ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", ps],
            stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
            text=True, encoding="utf-8", errors="replace", bufsize=1,
            creationflags=subprocess.CREATE_NO_WINDOW)   # 别弹黑色控制台窗口
        self.q = queue.Queue()

        def _pump(out, q):
            for line in out:
                q.put(line.rstrip("\r\n"))
            q.put(None)

        self.reader = threading.Thread(target=_pump, args=(self.proc.stdout, self.q), daemon=True)
        self.reader.start()
        if self._read(30) != "READY":
            self.close()
            raise RuntimeError("渲染进程启动失败")

    def _read(self, timeout):
        try:
            line = self.q.get(timeout=timeout)
        except Exception:
            raise RuntimeError("渲染进程超时")
        if line is None:
            raise RuntimeError("渲染进程已退出")
        return line

    def export(self, src, out_dir, slides=None, timeout=120):
        """slides=None 表示全部页；否则只导出这些页（1 起）。返回总页数。"""
        last_err = None
        for attempt in range(2):
            try:
                if self.proc is None or self.proc.poll() is not None:
                    self._start()
                which = "*" if not slides else ",".join(str(x) for x in sorted(slides))
                self.proc.stdin.write("EXPORT\t%s\t%s\t%s\n" % (os.path.abspath(src), out_dir, which))
                self.proc.stdin.flush()
                line = self._read(timeout)
                if line.startswith("OK"):
                    parts = line.split("\t")
                    return int(parts[1]) if len(parts) > 1 and parts[1].isdigit() else 0
                last_err = line.split("\t", 1)[-1] if "\t" in line else line
            except Exception as e:
                last_err = str(e)
                self.close()
                time.sleep(0.3)
        raise RuntimeError(last_err or "export failed")

    def close(self):
        p, self.proc = self.proc, None
        if p is None:
            return
        try:
            if p.poll() is None:
                try:
                    p.stdin.write("QUIT\n")
                    p.stdin.flush()
                except Exception:
                    pass
                try:
                    p.wait(timeout=3)
                except Exception:
                    p.kill()
        except Exception:
            pass


WORKER = RenderWorker()


def export_pptx(pptx_path, out_dir, slides=None, width=EXPORT_W, height=EXPORT_H):
    """用常驻渲染进程导出（失败时退回一次性 PowerShell 脚本）。返回总页数。"""
    try:
        n = WORKER.export(pptx_path, out_dir, slides)
        if n > 0:
            return n
    except Exception:
        pass
    # 兜底：一次性脚本，导出全部页
    ps = os.path.join(HERE, "_export_slides.ps1")
    r = subprocess.run(
        ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", ps,
         "-Src", os.path.abspath(pptx_path), "-OutDir", out_dir,
         "-Width", str(width), "-Height", str(height)],
        capture_output=True, text=True, timeout=180,
        creationflags=subprocess.CREATE_NO_WINDOW)
    if r.returncode != 0:
        msg = (r.stderr or r.stdout or "export failed").strip()
        raise RuntimeError(msg.splitlines()[0][:300] if msg else "export failed")
    n = len([f for f in os.listdir(out_dir) if f.lower().endswith(".png")])
    if n == 0:
        raise RuntimeError("PowerPoint 没有导出任何页面")
    return n


# ---------------- 共享状态 ----------------

LOCK = threading.Lock()
EDIT_LOCK = threading.Lock()     # 保护 pptx 文件本身：导出/读形状/写入 互斥
STATE = {
    "pptx": None,
    "name": "",
    "render_id": 0,
    "slides": 0,
    "changed": [],
    "rendering": False,
    "error": None,
    "updated_at": "",
    "ready": False,
    "undo": 0,
}
PREV_HASH = {}   # slide_no -> sha1
UNDO = []        # 备份 pptx 路径栈
SELF_MTIMES = set()
PENDING = {"all": False, "slides": set()}   # 网页编辑动过的页（只重渲染这些页）
PIC_CACHE = {}   # (path, mtime_ns, slide, i) -> (bytes, content_type)
SHAPE_CACHE = {"key": None, "prs": None}   # 缓存已解析的 pptx，避免 /api/shapes 每次都重新打开
SHAPE_LOCK = threading.Lock()
RENDER_WAKE = threading.Event()            # 网页保存后立刻叫醒 watcher，不用等轮询间隔
LOCKS_PATH = os.path.join(RUNTIME, "locks.json")
LOCKS = {}       # "abs_pptx|slide|shape名" -> True（锁定后网页里选不中）
_undo_seq = 0


def _load_locks():
    global LOCKS
    try:
        with open(LOCKS_PATH, "r", encoding="utf-8") as f:
            LOCKS = json.load(f)
        if not isinstance(LOCKS, dict):
            LOCKS = {}
    except Exception:
        LOCKS = {}


def _save_locks():
    try:
        os.makedirs(RUNTIME, exist_ok=True)
        with open(LOCKS_PATH, "w", encoding="utf-8") as f:
            json.dump(LOCKS, f, ensure_ascii=False, indent=1)
    except Exception:
        pass


def _lock_key(path, slide_no, name):
    return "%s|%d|%s" % (os.path.abspath(path), slide_no, name or "")


def _is_default_locked(kind, txt, x, y, w, h, sw, sh):
    """背景整图、左上角校徽/校名、校训默认锁定（可在列表里点 🔒 手动解锁）。"""
    try:
        if kind == "picture":
            if w >= 0.85 * sw and h >= 0.85 * sh:      # 铺满整页的背景图
                return True
            if x <= 0.10 * sw and y <= 0.06 * sh and w <= 0.2 * sw and h <= 0.1 * sh:
                return True                             # 左上角小 logo / 校徽校名
        elif kind == "shape":
            if w >= 0.9 * sw and h >= 0.9 * sh and x <= 0.05 * sw and y <= 0.05 * sh:
                return True                             # 整页背景色块
        t = (txt or "").strip()
        if t == "忠信笃敬" or (t.endswith("忠信笃敬") and len(t) <= 12):
            return True                                 # 校训
    except Exception:
        pass
    return False


def _snapshot():
    with LOCK:
        d = dict(STATE)
        d["undo"] = len(UNDO)
        return d


def _set(**kw):
    with LOCK:
        STATE.update(kw)


def _sha1(path):
    h = hashlib.sha1()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 16), b""):
            h.update(chunk)
    return h.hexdigest()


def _clear_undo():
    while UNDO:
        p = UNDO.pop()
        try:
            os.remove(p.get("path") if isinstance(p, dict) else p)
        except OSError:
            pass


def _cleanup_old_renders(keep_ids):
    try:
        for name in os.listdir(RENDERS):
            if name.isdigit() and int(name) not in keep_ids:
                p = os.path.join(RENDERS, name)
                for f in os.listdir(p):
                    try:
                        os.remove(os.path.join(p, f))
                    except OSError:
                        pass
                try:
                    os.rmdir(p)
                except OSError:
                    pass
    except OSError:
        pass


# ---------------- pptx 读写（编辑） ----------------

def _emu2pt(v):
    return v / 12700.0


def _rgb_list(color_obj):
    try:
        if color_obj is not None and color_obj.type is not None:
            c = color_obj.rgb
            return [c[0], c[1], c[2]]
    except Exception:
        pass
    return None


def _fill_info(shp):
    try:
        from pptx.enum.dml import MSO_FILL
        if shp.fill.type == MSO_FILL.SOLID:
            return _rgb_list(shp.fill.fore_color)
    except Exception:
        pass
    return None


def _line_info(shp):
    try:
        lc = shp.line.color
        rgb = _rgb_list(lc)
        if rgb:
            w = shp.line.width.pt if shp.line.width is not None else 1.0
            return rgb, round(w, 2)
    except Exception:
        pass
    return None, 0


def _para_info(tf):
    from pptx.enum.text import PP_ALIGN
    out = []
    for p in tf.paragraphs:
        align = "LEFT"
        try:
            if p.alignment == PP_ALIGN.CENTER:
                align = "CENTER"
            elif p.alignment == PP_ALIGN.RIGHT:
                align = "RIGHT"
        except Exception:
            pass
        runs = []
        for r in p.runs:
            size = r.font.size.pt if r.font.size is not None else (p.font.size.pt if p.font.size is not None else 18)
            bold = r.font.bold if r.font.bold is not None else p.font.bold
            italic = r.font.italic if r.font.italic is not None else p.font.italic
            col = _rgb_list(r.font.color) or _rgb_list(p.font.color) or [0, 0, 0]
            runs.append({
                "text": r.text, "size": round(size, 1),
                "bold": bool(bold), "italic": bool(italic), "color": col,
                "font": r.font.name or None,
            })
        out.append({"align": align, "runs": runs})
    return out


def shapes_of(path, slide_no):
    """返回第 slide_no 页（1 起）的顶层对象列表。"""
    with SHAPE_LOCK:
        return _shapes_of(path, slide_no)


def _shapes_of(path, slide_no):
    from pptx import Presentation
    from pptx.enum.text import MSO_ANCHOR
    ap = os.path.abspath(path)
    with EDIT_LOCK:
        stt = os.stat(ap)
        key = (ap, stt.st_mtime_ns, stt.st_size)
        prs = SHAPE_CACHE.get("prs") if SHAPE_CACHE.get("key") == key else None
        if prs is None:
            prs = Presentation(path)
            SHAPE_CACHE["key"] = key
            SHAPE_CACHE["prs"] = prs
        mtime_ns = stt.st_mtime_ns
    sw, sh = _emu2pt(prs.slide_width), _emu2pt(prs.slide_height)
    slides = list(prs.slides)
    if slide_no < 1 or slide_no > len(slides):
        raise ValueError("页码超出范围")
    slide = slides[slide_no - 1]
    out = []
    for i, shp in enumerate(slide.shapes):
        try:
            stype = str(shp.shape_type)
        except Exception:
            stype = ""
        is_tbl = bool(getattr(shp, "has_table", False))
        is_tf = bool(getattr(shp, "has_text_frame", False)) and not is_tbl
        is_group = "GROUP" in stype or hasattr(shp, "shapes") and not is_tf and not is_tbl
        txt = ""
        if is_tf:
            txt = shp.text_frame.text
        elif is_group:
            parts = []
            try:
                for ch in shp.shapes:
                    if getattr(ch, "has_text_frame", False) and ch.text_frame.text.strip():
                        parts.append(ch.text_frame.text)
            except Exception:
                pass
            txt = " / ".join(parts)
        if is_group:
            kind = "group"
        elif is_tbl:
            kind = "table"
        elif "PICTURE" in stype:
            kind = "picture"
        elif "LINE" in stype and not is_tf:
            kind = "connector"
        elif txt.strip():
            kind = "text"
        else:
            kind = "shape"
        l = shp.left if shp.left is not None else 0
        t = shp.top if shp.top is not None else 0
        w = shp.width if shp.width is not None else 0
        h = shp.height if shp.height is not None else 0
        x_pt, y_pt, w_pt, h_pt = _emu2pt(l), _emu2pt(t), _emu2pt(w), _emu2pt(h)
        default_locked = _is_default_locked(kind, txt, x_pt, y_pt, w_pt, h_pt, sw, sh)
        lkey = _lock_key(path, slide_no, shp.name or "")
        if lkey in LOCKS:
            locked = bool(LOCKS[lkey])
        else:
            locked = default_locked
        d = {
            "i": i, "name": shp.name or "", "kind": kind,
            "x": round(x_pt, 2), "y": round(y_pt, 2),
            "w": round(w_pt, 2), "h": round(h_pt, 2),
            "text": txt,
            "editable": bool(is_tf),
            "locked": locked,
            "default_locked": default_locked,
        }
        # 给网页的"幽灵图层"用：只画该对象自身的样式信息
        try:
            d["fill"] = _fill_info(shp)
            lc, lw = _line_info(shp)
            d["line"] = lc
            d["line_w"] = lw
        except Exception:
            pass
        if is_tf:
            try:
                tf = shp.text_frame
                d["para"] = _para_info(tf)
                anc = "TOP"
                if tf.vertical_anchor == MSO_ANCHOR.MIDDLE:
                    anc = "MIDDLE"
                elif tf.vertical_anchor == MSO_ANCHOR.BOTTOM:
                    anc = "BOTTOM"
                d["anchor"] = anc
                d["m_l"] = round(_emu2pt(tf.margin_left), 1) if tf.margin_left is not None else 7.2
                d["m_r"] = round(_emu2pt(tf.margin_right), 1) if tf.margin_right is not None else 7.2
                d["m_t"] = round(_emu2pt(tf.margin_top), 1) if tf.margin_top is not None else 3.6
                d["m_b"] = round(_emu2pt(tf.margin_bottom), 1) if tf.margin_bottom is not None else 3.6
            except Exception:
                d["para"] = []
        if kind == "picture":
            d["pic_url"] = "/api/pic?slide=%d&i=%d&v=%d" % (slide_no, i, mtime_ns)
        if kind == "shape":
            try:
                from pptx.enum.shapes import MSO_SHAPE
                if shp.auto_shape_type == MSO_SHAPE.OVAL:
                    d["oval"] = True
            except Exception:
                pass
        if is_tbl:
            try:
                tb = shp.table
                rows, cols = len(tb.rows), len(tb.columns)
                d["table"] = {
                    "rows": rows, "cols": cols,
                    "cells": [[tb.cell(r, c).text_frame.text for c in range(cols)] for r in range(rows)],
                    "fmts": [[_para_info(tb.cell(r, c).text_frame) for c in range(cols)] for r in range(rows)],
                }
            except Exception:
                pass
        if kind == "group":
            try:
                chs = []
                for k, ch in enumerate(shp.shapes):
                    if getattr(ch, "has_text_frame", False) and not getattr(ch, "has_table", False):
                        chs.append({"ci": k, "text": ch.text_frame.text})
                d["children"] = chs
            except Exception:
                pass
        out.append(d)
    return {"slide": slide_no, "width": round(sw, 2), "height": round(sh, 2), "shapes": out}


def _smart_set_paragraph_text(p, new_text):
    """按字符差异更新段落文字，尽量保留各 run 的格式（加粗词、颜色等）。"""
    from difflib import SequenceMatcher
    runs = list(p.runs)
    old = "".join(r.text for r in runs)
    if new_text == old:
        return
    if not runs:
        if new_text:
            r = p.add_run()
            r.text = new_text
        return
    if len(runs) == 1:
        runs[0].text = new_text
        return

    # 老文本每个字符属于哪个 run
    owner = []
    for ri, r in enumerate(runs):
        owner.extend([ri] * len(r.text))

    # 新文本每个字符归到哪个 run
    new_owner = []
    sm = SequenceMatcher(None, old, new_text, autojunk=False)
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            new_owner.extend(owner[i1:i2])
        elif tag == "replace":
            n = j2 - j1
            ri = owner[i1] if i1 < len(owner) else (owner[-1] if owner else 0)
            new_owner.extend([ri] * n)
        elif tag == "insert":
            ri = owner[i1 - 1] if i1 > 0 else (owner[0] if owner else 0)
            new_owner.extend([ri] * (j2 - j1))
        # delete: 不产生新字符

    parts = [[] for _ in runs]
    for ch, ri in zip(new_text, new_owner):
        parts[ri].append(ch)
    for r, chars in zip(runs, parts):
        r.text = "".join(chars)


def _clone_para_format(src_para, dst_para):
    from copy import deepcopy
    from pptx.oxml.ns import qn
    sp, dp = src_para._p, dst_para._p
    pPr = sp.find(qn("a:pPr"))
    if pPr is not None:
        dp.insert(0, deepcopy(pPr))
    if src_para.runs:
        r = dst_para.add_run()
        rPr = src_para.runs[0]._r.find(qn("a:rPr"))
        if rPr is not None:
            r._r.insert(0, deepcopy(rPr))
        r.text = ""


def _set_tf_text(tf, new_text):
    """把整段文字改成 new_text（按段落保留 run 格式）；shape 和表格单元格共用。"""
    old_paras = list(tf.paragraphs)
    new_lines = new_text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    n_old, n_new = len(old_paras), len(new_lines)

    for j in range(min(n_old, n_new)):
        _smart_set_paragraph_text(tf.paragraphs[j], new_lines[j])
    if n_new > n_old:
        last_src = tf.paragraphs[n_old - 1]
        for j in range(n_old, n_new):
            para = tf.add_paragraph()
            _clone_para_format(last_src, para)
            _smart_set_paragraph_text(para, new_lines[j])
    elif n_new < n_old:
        for para in list(tf.paragraphs)[n_new:]:
            para._p.getparent().remove(para._p)


def _apply_text(prs, slide_no, i, new_text):
    slides = list(prs.slides)
    shp = slides[slide_no - 1].shapes[i]
    if not (getattr(shp, "has_text_frame", False) and not getattr(shp, "has_table", False)):
        raise ValueError("这个对象不支持改文字")
    _set_tf_text(shp.text_frame, new_text)


def _apply_delete_many(prs, slide_no, indices):
    slide = list(prs.slides)[slide_no - 1]
    shapes = list(slide.shapes)
    ks = sorted(set(int(x) for x in indices), reverse=True)
    for k in ks:
        if not (0 <= k < len(shapes)):
            raise ValueError("对象序号超出: %s" % k)
        el = shapes[k]._element
        el.getparent().remove(el)


def _apply_geom_many(prs, slide_no, items):
    for it in items:
        _apply_geom(prs, slide_no, int(it["i"]), it["x"], it["y"], it["w"], it["h"])


def _apply_zorder(prs, slide_no, i, dir_):
    slide = list(prs.slides)[slide_no - 1]
    shapes = list(slide.shapes)
    n = len(shapes)
    if not (0 <= i < n):
        raise ValueError("对象序号超出")
    el = shapes[i]._element
    elems = [s._element for s in shapes]
    k = i
    if dir_ == "up":
        t = min(n - 1, k + 1)
    elif dir_ == "down":
        t = max(0, k - 1)
    elif dir_ == "top":
        t = n - 1
    elif dir_ == "bottom":
        t = 0
    else:
        raise ValueError("zorder dir 不对")
    if t == k:
        return
    parent = el.getparent()
    parent.remove(el)
    rest = [e for e in elems if e is not el]
    if t >= len(rest):
        if rest:
            rest[-1].addnext(el)
        else:
            parent.append(el)
    else:
        rest[t].addprevious(el)


def _apply_copy(prs, slide_no, i):
    from copy import deepcopy
    from pptx.util import Emu
    slide = list(prs.slides)[slide_no - 1]
    shapes = list(slide.shapes)
    if not (0 <= i < len(shapes)):
        raise ValueError("对象序号超出")
    shp = shapes[i]
    new_el = deepcopy(shp._element)
    shp._element.addnext(new_el)
    try:
        new_shp = shapes[i + 1]
        new_shp.left = Emu(int(new_shp.left or 0) + 12 * 12700)
        new_shp.top = Emu(int(new_shp.top or 0) + 12 * 12700)
    except Exception:
        pass


def _apply_add_text(prs, slide_no, x, y, w, h, text):
    from pptx.util import Pt
    from pptx.dml.color import RGBColor
    slide = list(prs.slides)[slide_no - 1]
    tb = slide.shapes.add_textbox(Pt(float(x)), Pt(float(y)), Pt(float(w)), Pt(float(h)))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.text = str(text if text is not None else "文本")
    for p in tf.paragraphs:
        for r in p.runs:
            r.font.size = Pt(18)
            r.font.color.rgb = RGBColor(0x1F, 0x2A, 0x37)
            _set_run_font(r, "Microsoft YaHei")


def _apply_add_rect(prs, slide_no, x, y, w, h):
    from pptx.util import Pt
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    slide = list(prs.slides)[slide_no - 1]
    sp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Pt(float(x)), Pt(float(y)), Pt(float(w)), Pt(float(h)))
    sp.fill.solid()
    sp.fill.fore_color.rgb = RGBColor(0xE3, 0xE8, 0xEF)
    try:
        sp.line.fill.background()
    except Exception:
        pass
    try:
        sp.shadow.inherit = False
    except Exception:
        pass


def _apply_replace_image(prs, slide_no, i, b64data):
    import base64
    import io
    from pptx.oxml.ns import qn
    from pptx.util import Emu
    slide = list(prs.slides)[slide_no - 1]
    shp = slide.shapes[i]
    if "PICTURE" not in str(shp.shape_type):
        raise ValueError("不是图片对象")
    raw = base64.b64decode((b64data or "").split(",", 1)[-1])
    if not raw:
        raise ValueError("没有图片数据")
    image_part, rId = slide.part.get_or_add_image_part(io.BytesIO(raw))
    blips = shp._element.xpath(".//a:blip")
    if not blips:
        raise ValueError("找不到图片引用")
    blips[0].set(qn("r:embed"), rId)
    # 保持新图比例，居中放进原来的框里（不拉伸变形）
    try:
        from pptx.parts.image import Image as _PImg
        iw, ih = _PImg.from_blob(raw).size
        box_w, box_h = int(shp.width or 0), int(shp.height or 0)
        if iw and ih and box_w and box_h:
            if iw / ih > box_w / box_h:
                nw, nh = box_w, int(round(box_w * ih / iw))
            else:
                nw, nh = int(round(box_h * iw / ih)), box_h
            left = int(shp.left or 0) + (box_w - nw) // 2
            top = int(shp.top or 0) + (box_h - nh) // 2
            shp.left = Emu(left)
            shp.top = Emu(top)
            shp.width = Emu(nw)
            shp.height = Emu(nh)
    except Exception:
        pass


def _tbl_shape(prs, slide_no, i):
    shp = list(prs.slides)[slide_no - 1].shapes[i]
    if not getattr(shp, "has_table", False):
        raise ValueError("不是表格")
    return shp


def _table_add_row(prs, slide_no, i):
    from copy import deepcopy
    from pptx.oxml.ns import qn
    tbl = _tbl_shape(prs, slide_no, i).table
    trs = tbl._tbl.findall(qn("a:tr"))
    new_tr = deepcopy(trs[-1])
    trs[-1].addnext(new_tr)
    cols = len(tbl.columns)
    for c in range(cols):
        _set_tf_text(tbl.cell(len(tbl.rows) - 1, c).text_frame, "")


def _table_del_row(prs, slide_no, i):
    from pptx.oxml.ns import qn
    tbl = _tbl_shape(prs, slide_no, i).table
    trs = tbl._tbl.findall(qn("a:tr"))
    if len(trs) <= 1:
        raise ValueError("至少保留一行")
    trs[-1].getparent().remove(trs[-1])


def _table_add_col(prs, slide_no, i):
    from copy import deepcopy
    from pptx.oxml.ns import qn
    tbl = _tbl_shape(prs, slide_no, i).table
    grid = tbl._tbl.find(qn("a:tblGrid"))
    gcols = grid.findall(qn("a:gridCol"))
    grid.append(deepcopy(gcols[-1]))
    for tr in tbl._tbl.findall(qn("a:tr")):
        tcs = tr.findall(qn("a:tc"))
        tcs[-1].addnext(deepcopy(tcs[-1]))
    cols = len(tbl.columns)
    rows = len(tbl.rows)
    for r in range(rows):
        _set_tf_text(tbl.cell(r, cols - 1).text_frame, "")


def _table_del_col(prs, slide_no, i):
    from pptx.oxml.ns import qn
    tbl = _tbl_shape(prs, slide_no, i).table
    grid = tbl._tbl.find(qn("a:tblGrid"))
    gcols = grid.findall(qn("a:gridCol"))
    if len(gcols) <= 1:
        raise ValueError("至少保留一列")
    grid.remove(gcols[-1])
    for tr in tbl._tbl.findall(qn("a:tr")):
        tcs = tr.findall(qn("a:tc"))
        if tcs:
            tr.remove(tcs[-1])


def _table_format(prs, slide_no, i, r, c, fields):
    shp = _tbl_shape(prs, slide_no, i)
    cell = shp.table.cell(int(r), int(c))
    _apply_format_tf(cell.text_frame, fields)


def _apply_ungroup(prs, slide_no, i):
    """取消组合：把子对象按组合的缩放/偏移换算回幻灯片坐标，逐个放入页面（旋转/翻转忽略）。"""
    from pptx.oxml.ns import qn
    slide = list(prs.slides)[slide_no - 1]
    shp = slide.shapes[i]
    if not hasattr(shp, "shapes"):
        raise ValueError("不是组合")
    el = shp._element
    grp_spPr = el.find(qn("p:grpSpPr"))
    xfrm = grp_spPr.find(qn("a:xfrm")) if grp_spPr is not None else None

    def _pair(node, tag):
        n = node.find(qn(tag)) if node is not None else None
        if n is None:
            return None
        return (int(n.get("x", 0)), int(n.get("y", 0)), int(n.get("cx", 0)), int(n.get("cy", 0)))

    off = _pair(xfrm, "a:off")
    ext = _pair(xfrm, "a:ext")
    ch_off = _pair(xfrm, "a:chOff")
    ch_ext = _pair(xfrm, "a:chExt")
    sx = (ext[2] / ch_ext[2]) if (ext and ch_ext and ch_ext[2]) else 1.0
    sy = (ext[3] / ch_ext[3]) if (ext and ch_ext and ch_ext[3]) else 1.0
    children = list(shp.shapes)
    parent = el.getparent()
    anchor = el
    for ch in children:
        cel = ch._element
        cxfrm = None
        spPr = cel.find(qn("p:spPr"))
        if spPr is not None:
            cxfrm = spPr.find(qn("a:xfrm"))
        if cxfrm is None and cel.tag == qn("p:grpSp"):
            gp = cel.find(qn("p:grpSpPr"))
            cxfrm = gp.find(qn("a:xfrm")) if gp is not None else None
        if cxfrm is not None and off and ch_off:
            no = cxfrm.find(qn("a:off"))
            ne = cxfrm.find(qn("a:ext"))
            if no is not None:
                no.set("x", str(int(round(off[0] + (int(no.get("x", 0)) - ch_off[0]) * sx))))
                no.set("y", str(int(round(off[1] + (int(no.get("y", 0)) - ch_off[1]) * sy))))
            if ne is not None:
                ne.set("cx", str(int(round(int(ne.get("cx", 0)) * sx))))
                ne.set("cy", str(int(round(int(ne.get("cy", 0)) * sy))))
        cel.getparent().remove(cel)
        anchor.addnext(cel)
        anchor = cel
    parent.remove(el)


def _apply_table_cell(prs, slide_no, i, r, c, text):
    slide = list(prs.slides)[slide_no - 1]
    shp = slide.shapes[i]
    if not getattr(shp, "has_table", False):
        raise ValueError("不是表格")
    cell = shp.table.cell(int(r), int(c))
    _set_tf_text(cell.text_frame, str(text))


def _apply_group_text(prs, slide_no, i, ci, text):
    slide = list(prs.slides)[slide_no - 1]
    shp = slide.shapes[i]
    if not hasattr(shp, "shapes"):
        raise ValueError("不是组合")
    ch = list(shp.shapes)[int(ci)]
    if not (getattr(ch, "has_text_frame", False) and not getattr(ch, "has_table", False)):
        raise ValueError("该子对象没有文字")
    _set_tf_text(ch.text_frame, str(text))


def _copy_shape_to_slide(shp, src_slide, dst_slide):
    """把一个形状（含图片引用）深拷贝到另一页。"""
    from copy import deepcopy
    from pptx.oxml.ns import qn
    import io
    el = deepcopy(shp._element)
    try:
        for blip in el.xpath(".//a:blip"):
            rid = blip.get(qn("r:embed"))
            if not rid:
                continue
            part = src_slide.part.related_part(rid)
            _, new_rid = dst_slide.part.get_or_add_image_part(io.BytesIO(part.blob))
            blip.set(qn("r:embed"), new_rid)
    except Exception:
        pass
    dst_slide.shapes._spTree.append(el)


def _apply_page_add(prs):
    layouts = list(prs.slide_layouts)
    layout = min(layouts, key=lambda l: len(l.placeholders)) if layouts else None
    new_slide = prs.slides.add_slide(layout)
    # 版式自带的占位符删掉（有的模板只有一个带 3 个占位符的版式）
    for shp in list(new_slide.shapes):
        try:
            if getattr(shp, "is_placeholder", False):
                shp._element.getparent().remove(shp._element)
        except Exception:
            pass
    # 从第 1 页复制"默认锁定"的模板元素（背景图/校徽校名/校训），让新页不秃
    try:
        slides = list(prs.slides)
        src = slides[0]
        sw, sh = _emu2pt(prs.slide_width), _emu2pt(prs.slide_height)
        for shp in list(src.shapes):
            try:
                stype = str(shp.shape_type)
                is_tbl = bool(getattr(shp, "has_table", False))
                is_tf = bool(getattr(shp, "has_text_frame", False)) and not is_tbl
                txt = shp.text_frame.text if is_tf else ""
                if "GROUP" in stype:
                    kind = "group"
                elif is_tbl:
                    kind = "table"
                elif "PICTURE" in stype:
                    kind = "picture"
                elif txt.strip():
                    kind = "text"
                else:
                    kind = "shape"
                if _is_default_locked(kind, txt,
                                      _emu2pt(shp.left or 0), _emu2pt(shp.top or 0),
                                      _emu2pt(shp.width or 0), _emu2pt(shp.height or 0),
                                      sw, sh):
                    _copy_shape_to_slide(shp, src, new_slide)
            except Exception:
                pass
    except Exception:
        pass


def _apply_page_delete(prs, slide_no):
    sldId_lst = prs.slides._sldIdLst
    ids = list(sldId_lst)
    if len(ids) <= 1:
        raise ValueError("至少保留一页")
    if not (1 <= slide_no <= len(ids)):
        raise ValueError("页码超出")
    sldId = ids[slide_no - 1]
    rId = sldId.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
    prs.part.drop_rel(rId)
    sldId_lst.remove(sldId)


def _apply_page_move(prs, slide_no, dir_):
    sldId_lst = prs.slides._sldIdLst
    ids = list(sldId_lst)
    n = len(ids)
    if not (1 <= slide_no <= n):
        raise ValueError("页码超出")
    k = slide_no - 1
    t = k - 1 if dir_ == "up" else (k + 1 if dir_ == "down" else k)
    if not (0 <= t < n) or t == k:
        return
    el = ids[k]
    el.getparent().remove(el)
    rest = [e for e in ids if e is not el]
    if t >= len(rest):
        rest[-1].addnext(el)
    else:
        rest[t].addprevious(el)


def _set_run_font(run, name):
    """字体：latin 和中文(ea) 都设上，否则中文仍用主题字体。"""
    try:
        from pptx.oxml.ns import qn
        run.font.name = name
        rPr = run._r.get_or_add_rPr()
        ea = rPr.find(qn("a:ea"))
        if ea is None:
            ea = rPr.makeelement(qn("a:ea"), {})
            lat = rPr.find(qn("a:latin"))
            if lat is not None:
                lat.addnext(ea)
            else:
                rPr.append(ea)
        ea.set("typeface", name)
    except Exception:
        pass


def _fmt_run(r, f):
    """对一个 run 应用格式字段（size/bold/italic/color/font）。"""
    from pptx.util import Pt
    from pptx.dml.color import RGBColor
    try:
        if f.get("size"):
            r.font.size = Pt(float(f["size"]))
        if "bold" in f:
            r.font.bold = bool(f["bold"])
        if "italic" in f:
            r.font.italic = bool(f["italic"])
        if f.get("color"):
            c = f["color"]
            r.font.color.rgb = RGBColor(int(c[0]), int(c[1]), int(c[2]))
        if f.get("font"):
            _set_run_font(r, str(f["font"]))
    except Exception:
        pass


def _format_para_range(p, ls, le, f):
    """把段落内字符区间 [ls, le) 的格式改掉；必要时把一个 run 拆成几个（富文本）。"""
    from copy import deepcopy
    from pptx.text.text import _Run
    pos = 0
    for r in list(p.runs):
        t = r.text
        n = len(t)
        rs, re_ = pos, pos + n
        pos = re_
        if n == 0 or re_ <= ls or rs >= le:
            continue
        a = max(ls, rs) - rs
        b = min(le, re_) - rs
        if a == 0 and b == n:
            _fmt_run(r, f)
            continue
        template = deepcopy(r._r)          # 先存一份原样式，再改原 run
        segs = []
        if a > 0:
            segs.append((t[:a], False))
        segs.append((t[a:b], True))
        if b < n:
            segs.append((t[b:], False))
        r.text = segs[0][0]
        if segs[0][1]:
            _fmt_run(r, f)
        anchor = r._r
        for seg_text, hit in segs[1:]:
            new_el = deepcopy(template)
            anchor.addnext(new_el)
            nr = _Run(new_el, r._parent)
            nr.text = seg_text
            if hit:
                _fmt_run(nr, f)
            anchor = new_el


def _apply_format_tf(tf, f):
    """对一个 TextFrame 整段应用格式字段（shape 和表格单元格共用）。"""
    from pptx.util import Pt
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN
    amap = {"LEFT": PP_ALIGN.LEFT, "CENTER": PP_ALIGN.CENTER, "RIGHT": PP_ALIGN.RIGHT}
    for p in tf.paragraphs:
        if f.get("align") in amap:
            p.alignment = amap[f["align"]]
        targets = list(p.runs)
        if not targets:
            if f.get("size"):
                p.font.size = Pt(float(f["size"]))
            if "bold" in f:
                p.font.bold = bool(f["bold"])
            if "italic" in f:
                p.font.italic = bool(f["italic"])
            if f.get("color"):
                p.font.color.rgb = RGBColor(int(f["color"][0]), int(f["color"][1]), int(f["color"][2]))
            if f.get("font"):
                p.font.name = str(f["font"])
            continue
        for r in targets:
            _fmt_run(r, f)


def _apply_format(prs, slide_no, i, f):
    """改文字格式：size / bold / italic / color([r,g,b]) / align / font，作用到该对象的全部文字。"""
    shp = list(prs.slides)[slide_no - 1].shapes[i]
    if not (getattr(shp, "has_text_frame", False) and not getattr(shp, "has_table", False)):
        raise ValueError("这个对象不支持文字格式")
    _apply_format_tf(shp.text_frame, f)


def _apply_format_range(prs, slide_no, i, start, end, f):
    """富文本：只改 tf.text 中字符区间 [start, end) 的格式（对齐按被选中的段落整段生效）。"""
    from pptx.enum.text import PP_ALIGN
    shp = list(prs.slides)[slide_no - 1].shapes[i]
    if not (getattr(shp, "has_text_frame", False) and not getattr(shp, "has_table", False)):
        raise ValueError("这个对象不支持文字格式")
    tf = shp.text_frame
    amap = {"LEFT": PP_ALIGN.LEFT, "CENTER": PP_ALIGN.CENTER, "RIGHT": PP_ALIGN.RIGHT}
    ff = {k: v for k, v in f.items() if k != "align"}
    off = 0
    for p in tf.paragraphs:
        plen = sum(len(r.text) for r in p.runs)
        ps, pe = off, off + plen
        lo = max(start, ps) - ps
        hi = min(end, pe) - ps
        if hi > lo:
            if f.get("align") in amap:
                p.alignment = amap[f["align"]]
            if ff:
                _format_para_range(p, lo, hi, ff)
        off = pe + 1           # 段落之间的 "\n" 占一个字符


def _apply_geom(prs, slide_no, i, x, y, w, h):
    from pptx.util import Emu
    slides = list(prs.slides)
    shp = slides[slide_no - 1].shapes[i]
    x = max(-200.0, float(x))
    y = max(-200.0, float(y))
    w = max(4.0, float(w))
    h = max(4.0, float(h))
    shp.left = Emu(int(round(x * 12700)))
    shp.top = Emu(int(round(y * 12700)))
    shp.width = Emu(int(round(w * 12700)))
    shp.height = Emu(int(round(h * 12700)))


def _blocking_pptx_owners(path):
    """粗略判断 pptx 是否被 PowerPoint/WPS 占用（PowerShell 打开的文件句柄）。"""
    return False


def _log_edit(rec):
    """把网页里的每次修改记一行到 _live/edits.jsonl，方便 AI 事后查看用户改了啥。"""
    try:
        rec = dict(rec)
        rec["ts"] = time.strftime("%Y-%m-%d %H:%M:%S")
        if "file" not in rec:
            try:
                rec["file"] = os.path.basename(_snapshot().get("pptx") or "")
            except Exception:
                rec["file"] = ""
        with open(os.path.join(RUNTIME, "edits.jsonl"), "a", encoding="utf-8") as f:
            f.write(json.dumps(rec, ensure_ascii=False) + "\n")
    except Exception:
        pass


def _snapshot_version(path, reason=""):
    """把当前 pptx 状态存一份长期备份到 _live/versions/<文件名>/，每个文件留最近 30 份。
    内容和最新一份相同就不存；网页连续高频编辑 3 秒内只留一份（避免把 30 份备份冲掉）。"""
    try:
        if not path or not os.path.isfile(path):
            return None
        stem = os.path.splitext(os.path.basename(path))[0]
        d = os.path.join(VERSIONS_DIR, stem)
        os.makedirs(d, exist_ok=True)
        files = sorted(f for f in os.listdir(d) if f.endswith(".pptx"))
        if files:
            newest = os.path.join(d, files[-1])
            try:
                if os.path.getsize(newest) == os.path.getsize(path) and _sha1(newest) == _sha1(path):
                    return newest
            except Exception:
                pass
            if reason == "web":
                try:
                    if time.time() - os.path.getmtime(newest) < 3.0:
                        return newest
                except Exception:
                    pass
        base = time.strftime("%Y%m%d_%H%M%S") + ("_" + reason if reason else "")
        dst = os.path.join(d, base + ".pptx")
        n = 1
        while os.path.exists(dst):
            dst = os.path.join(d, "%s_%d.pptx" % (base, n))
            n += 1
        shutil.copyfile(path, dst)
        files = sorted(f for f in os.listdir(d) if f.endswith(".pptx"))
        for f in files[:-30]:
            try:
                os.remove(os.path.join(d, f))
            except OSError:
                pass
        return dst
    except Exception:
        return None


def _cleanup_runtime():
    """清理 _live 运行目录：截断过长的 edits.jsonl、删临时文件、删空渲染目录。"""
    try:
        # edits.jsonl 太长就只留最近 3000 行
        ep = os.path.join(RUNTIME, "edits.jsonl")
        if os.path.isfile(ep):
            try:
                if os.path.getsize(ep) > 800 * 1024:
                    with open(ep, "r", encoding="utf-8", errors="replace") as f:
                        lines = f.readlines()
                    with open(ep, "w", encoding="utf-8") as f:
                        f.writelines(lines[-3000:])
            except Exception:
                pass
        # 临时文件
        for name in ("_edit_tmp.pptx", "_undo_tmp.pptx"):
            p = os.path.join(RUNTIME, name)
            if os.path.isfile(p):
                try:
                    os.remove(p)
                except OSError:
                    pass
        # versions：每本书只留最近 30 份（_snapshot_version 里已做，这里兜底）
        if os.path.isdir(VERSIONS_DIR):
            for stem in os.listdir(VERSIONS_DIR):
                d = os.path.join(VERSIONS_DIR, stem)
                if os.path.isdir(d):
                    files = sorted(f for f in os.listdir(d) if f.endswith(".pptx"))
                    for f in files[:-30]:
                        try:
                            os.remove(os.path.join(d, f))
                        except OSError:
                            pass
        # 清理很久以前的渲染目录（只保留最新两份由 watcher 负责）
        if os.path.isdir(RENDERS):
            dirs = sorted([n for n in os.listdir(RENDERS) if n.isdigit()], key=int)
            for n in dirs[:-2]:
                p = os.path.join(RENDERS, n)
                for f in os.listdir(p):
                    try:
                        os.remove(os.path.join(p, f))
                    except OSError:
                        pass
                try:
                    os.rmdir(p)
                except OSError:
                    pass
    except Exception:
        pass


def do_edit(op, payload):
    """执行一次编辑（或 undo）。返回 None；出错抛异常。"""
    global _undo_seq
    with EDIT_LOCK:
        path = _snapshot()["pptx"]
        if not path or not os.path.isfile(path):
            raise RuntimeError("当前没有找到要编辑的 pptx")
        os.makedirs(UNDO_DIR, exist_ok=True)
        if op == "undo":
            if not UNDO:
                raise RuntimeError("没有可撤销的操作")
            entry = UNDO.pop()
            if isinstance(entry, dict):
                bk = entry.get("path")
                u_slides = set(entry.get("slides") or [])
                u_all = bool(entry.get("all"))
            else:                      # 兼容旧格式
                bk, u_slides, u_all = entry, set(), True
            tmp = os.path.join(RUNTIME, "_undo_tmp.pptx")
            shutil.copyfile(bk, tmp)
            try:
                os.replace(tmp, path)
            except PermissionError:
                UNDO.append(entry)
                try:
                    os.remove(tmp)
                except OSError:
                    pass
                raise RuntimeError("文件被占用（是不是在 PowerPoint 里开着？先关掉再试）")
            try:
                os.remove(bk)
            except OSError:
                pass
            SELF_MTIMES.add(os.stat(path).st_mtime_ns)
            with LOCK:
                if u_all or not u_slides:
                    PENDING["all"] = True
                else:
                    PENDING["slides"].update(u_slides)
            RENDER_WAKE.set()
            _log_edit({"op": "undo"})
            return

        from pptx import Presentation
        prs = Presentation(path)
        slide_no = int(payload.get("slide", 0))
        if slide_no < 1:
            raise ValueError("缺页码")
        idx = int(payload.get("i", 0))
        name = ""
        try:
            name = list(prs.slides)[slide_no - 1].shapes[idx].name or ""
        except Exception:
            pass
        if op == "text":
            new_text = str(payload.get("text", ""))
            _apply_text(prs, slide_no, idx, new_text)
        elif op == "format":
            fields = dict(payload.get("fields") or {})
            if payload.get("start") is not None and payload.get("end") is not None \
                    and int(payload["end"]) > int(payload["start"]):
                _apply_format_range(prs, slide_no, idx,
                                    int(payload["start"]), int(payload["end"]), fields)
            else:
                _apply_format(prs, slide_no, idx, fields)
        elif op == "delete":
            shp = list(prs.slides)[slide_no - 1].shapes[idx]
            el = shp._element
            el.getparent().remove(el)
        elif op == "delete_many":
            _apply_delete_many(prs, slide_no, payload.get("indices") or [])
        elif op == "geom":
            _apply_geom(prs, slide_no, idx,
                        payload["x"], payload["y"], payload["w"], payload["h"])
        elif op == "geom_many":
            _apply_geom_many(prs, slide_no, payload.get("items") or [])
        elif op == "zorder":
            _apply_zorder(prs, slide_no, idx, payload.get("dir", ""))
        elif op == "copy":
            _apply_copy(prs, slide_no, idx)
        elif op == "add_text":
            _apply_add_text(prs, slide_no, payload["x"], payload["y"],
                            payload["w"], payload["h"], payload.get("text", "文本"))
        elif op == "add_rect":
            _apply_add_rect(prs, slide_no, payload["x"], payload["y"],
                            payload["w"], payload["h"])
        elif op == "replace_image":
            _apply_replace_image(prs, slide_no, idx, payload.get("data", ""))
        elif op == "table_cell":
            _apply_table_cell(prs, slide_no, idx, payload["r"], payload["c"], payload.get("text", ""))
        elif op == "table_add_row":
            _table_add_row(prs, slide_no, idx)
        elif op == "table_del_row":
            _table_del_row(prs, slide_no, idx)
        elif op == "table_add_col":
            _table_add_col(prs, slide_no, idx)
        elif op == "table_del_col":
            _table_del_col(prs, slide_no, idx)
        elif op == "table_format":
            fields = dict(payload.get("fields") or {})
            _table_format(prs, slide_no, idx, payload["r"], payload["c"], fields)
        elif op == "ungroup":
            _apply_ungroup(prs, slide_no, idx)
        elif op == "group_text":
            _apply_group_text(prs, slide_no, idx, payload["ci"], payload.get("text", ""))
        elif op == "page_add":
            _apply_page_add(prs)
        elif op == "page_delete":
            _apply_page_delete(prs, slide_no)
        elif op == "page_move":
            _apply_page_move(prs, slide_no, payload.get("dir", "up"))
        else:
            raise ValueError("未知操作: %s" % op)

        _undo_seq += 1
        bk = os.path.join(UNDO_DIR, "%05d.pptx" % _undo_seq)
        shutil.copyfile(path, bk)
        tmp = os.path.join(RUNTIME, "_edit_tmp.pptx")
        prs.save(tmp)
        try:
            os.replace(tmp, path)
        except PermissionError:
            for f in (tmp, bk):
                try:
                    os.remove(f)
                except OSError:
                    pass
            raise RuntimeError("保存失败：文件被占用（是不是在 PowerPoint 里开着？先关掉再试）")
        SELF_MTIMES.add(os.stat(path).st_mtime_ns)
        is_page_op = op in ("page_add", "page_delete", "page_move")
        with LOCK:
            if is_page_op:
                PENDING["all"] = True
            else:
                PENDING["slides"].add(slide_no)
        RENDER_WAKE.set()
        UNDO.append({"path": bk, "slides": {slide_no}, "all": is_page_op})
        while len(UNDO) > 30:
            old = UNDO.pop(0)
            try:
                os.remove(old.get("path") if isinstance(old, dict) else old)
            except OSError:
                pass
        if _undo_seq % 25 == 0:
            _cleanup_runtime()
        _snapshot_version(path, "web")
        rec = {"op": op, "slide": slide_no, "i": idx, "name": name}
        if op == "text":
            rec["text"] = new_text
        elif op == "format":
            rec["fields"] = fields
            if payload.get("start") is not None and payload.get("end") is not None:
                rec["start"], rec["end"] = int(payload["start"]), int(payload["end"])
        elif op == "geom":
            rec.update(x=payload["x"], y=payload["y"], w=payload["w"], h=payload["h"])
        elif op == "geom_many":
            rec["items"] = payload.get("items")
        elif op == "delete_many":
            rec["indices"] = payload.get("indices")
        elif op == "zorder":
            rec["dir"] = payload.get("dir")
        elif op == "table_cell":
            rec.update(r=payload.get("r"), c=payload.get("c"), text=payload.get("text"))
        elif op == "table_format":
            rec.update(r=payload.get("r"), c=payload.get("c"), fields=fields)
        elif op == "group_text":
            rec.update(ci=payload.get("ci"), text=payload.get("text"))
        _log_edit(rec)


# ---------------- 监视线程 ----------------

def watcher(args):
    global PREV_HASH
    last_sig = None
    candidate = None
    if args.path:
        candidate = os.path.abspath(args.path)
    root = os.path.abspath(args.dir) if args.dir else ROOT_REPORT
    interval = max(0.08, args.interval)

    try:
        WORKER._start()     # 预热：把 PowerPoint COM 先拉起来，第一次渲染也快
    except Exception:
        pass

    while True:
        try:
            target = None
            if candidate and os.path.isfile(candidate):
                target = candidate
            else:
                target = scan_newest(root)
                if target:
                    candidate = target
            if not target:
                _set(error="没找到 .pptx 文件，等待中…")
                time.sleep(interval)
                continue

            try:
                stt = os.stat(target)
                sig = (target, stt.st_mtime_ns, stt.st_size)
            except OSError:
                time.sleep(interval)
                continue

            if sig == last_sig:
                RENDER_WAKE.wait(interval)
                RENDER_WAKE.clear()
                continue

            # 网页自己改的（原子落盘，写完才可见）不用等；其他来源等文件写完
            if sig[1] not in SELF_MTIMES:
                time.sleep(min(0.3, max(0.12, interval)))
                try:
                    stt2 = os.stat(target)
                    if (target, stt2.st_mtime_ns, stt2.st_size) != sig:
                        continue
                except OSError:
                    continue

            rid = _snapshot()["render_id"] + 1
            out_dir = os.path.join(RENDERS, str(rid))
            ok, err, n = False, None, 0
            with EDIT_LOCK:
                # 上锁后再确认一次文件没变：之前读到的 sig 可能已被新保存覆盖，
                # 拿过期的 sig 判断会把网页自己的保存误判成外部修改（撤销栈被清空）
                try:
                    stt3 = os.stat(target)
                except OSError:
                    continue
                if (target, stt3.st_mtime_ns, stt3.st_size) != sig:
                    last_sig = None
                    continue
                last_sig = sig
                _set(rendering=True, error=None, pptx=target, name=os.path.basename(target))
                with LOCK:
                    if sig[1] in SELF_MTIMES:
                        SELF_MTIMES.discard(sig[1])
                        self_edit = True
                        full = PENDING["all"] or not PENDING["slides"]
                        req = set(PENDING["slides"])
                        PENDING["all"] = False
                        PENDING["slides"].clear()
                    else:
                        SELF_MTIMES.clear()
                        PENDING["all"] = False
                        PENDING["slides"].clear()
                        self_edit = False
                        full = True
                        req = set()
                if not self_edit:
                    _clear_undo()          # 外部（AI/脚本）改了文件 → 撤销栈作废
                    _snapshot_version(target, "ext")   # 给外部改后的状态留一份长期备份

                prev_rid = _snapshot()["render_id"]
                prev_dir = os.path.join(RENDERS, str(prev_rid)) if prev_rid else None
                prev_files = []
                if prev_dir and os.path.isdir(prev_dir):
                    prev_files = [f for f in os.listdir(prev_dir) if f.lower().endswith(".png")]
                if not prev_files:
                    full = True

                for attempt in range(3):
                    try:
                        if os.path.isdir(out_dir):
                            for f in os.listdir(out_dir):
                                try:
                                    os.remove(os.path.join(out_dir, f))
                                except OSError:
                                    pass
                        if not full:
                            # 增量：先拷上一版所有页图，再只重导被改动的页
                            os.makedirs(out_dir, exist_ok=True)
                            for f in prev_files:
                                shutil.copyfile(os.path.join(prev_dir, f), os.path.join(out_dir, f))
                        n = export_pptx(target, out_dir, None if full else req)
                        if not full and any((x < 1 or x > n) for x in req):
                            full = True
                            raise RuntimeError("页码超出范围，改为整页重渲染")
                        have = [f for f in os.listdir(out_dir) if f.lower().endswith(".png")]
                        if len(have) < n:
                            full = True
                            raise RuntimeError("页图不全，改为整页重渲染")
                        ok = True
                        break
                    except Exception as e:
                        err = str(e)
                        time.sleep(0.5)

            if not ok:
                _set(rendering=False, error="导出失败：%s" % err)
                last_sig = None
                time.sleep(0.6)
                continue

            new_hash = {}
            for i in range(1, n + 1):
                p = os.path.join(out_dir, "s%02d.png" % i)
                if os.path.isfile(p):
                    new_hash[i] = _sha1(p)
            if PREV_HASH and len(PREV_HASH) == len(new_hash):
                if full:
                    changed = sorted(i for i in new_hash if new_hash[i] != PREV_HASH.get(i))
                else:
                    changed = sorted(i for i in req if i in new_hash and new_hash[i] != PREV_HASH.get(i))
            else:
                changed = []
            PREV_HASH = new_hash

            _set(render_id=rid, slides=n, changed=changed, rendering=False,
                 error=None, ready=True, updated_at=time.strftime("%H:%M:%S"))
            _cleanup_old_renders({rid, rid - 1})
        except Exception as e:
            _set(rendering=False, error="监视线程异常：%s" % e)
            time.sleep(0.8)


# ---------------- HTTP ----------------

INDEX_HTML = r"""<!doctype html>
<html lang="zh">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>PPT 实时预览 · 可编辑</title>
<style>
  :root{
    --bg:#14161a; --panel:#1c1f25; --line:#2a2f38; --fg:#e6e8ec; --dim:#8b93a1;
    --acc:#4f9cf9; --hit:#34c77b; --warn:#f0b429;
  }
  *{box-sizing:border-box}
  html,body{margin:0;height:100%;background:var(--bg);color:var(--fg);
    font-family:"Microsoft YaHei","Segoe UI",sans-serif}
  #top{position:fixed;top:0;left:0;right:0;height:44px;z-index:10;display:flex;align-items:center;
    gap:12px;padding:0 16px;background:rgba(20,22,26,.94);border-bottom:1px solid var(--line);
    font-size:13px}
  #top b{font-size:14px;font-weight:600;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;max-width:34vw}
  button{background:#2a303a;color:var(--fg);border:1px solid #39414d;border-radius:6px;
    padding:4px 10px;font-size:12px;cursor:pointer;font-family:inherit}
  button:hover:not(:disabled){background:#343c48}
  button:disabled{opacity:.4;cursor:default}
  button.primary{background:var(--acc);border-color:var(--acc);color:#fff}
  button.primary:hover:not(:disabled){background:#3d8cf0}
  button.danger{border-color:#8a3b38;color:#ff8a80}
  button.danger:hover:not(:disabled){background:#4a2422}
  #dot{width:9px;height:9px;border-radius:50%;background:var(--dim);flex:none}
  #dot.on{background:var(--hit);box-shadow:0 0 0 3px rgba(52,199,123,.18)}
  #dot.busy{background:var(--warn);animation:pulse 1s infinite}
  @keyframes pulse{50%{opacity:.35}}
  .m{color:var(--dim)}
  #err{color:#ff7b72;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
  #time{margin-left:auto;color:var(--dim);white-space:nowrap}
  #wrap{display:flex;height:100%;padding-top:44px}
  #nav{width:52px;flex:none;overflow-y:auto;padding:10px 0;background:var(--panel);
    border-right:1px solid var(--line);display:flex;flex-direction:column;align-items:center;gap:4px}
  #nav a{display:flex;align-items:center;justify-content:center;width:34px;height:26px;border-radius:5px;
    color:var(--dim);text-decoration:none;font-size:12px}
  #nav a:hover{background:#262b34;color:var(--fg)}
  #nav a.cur{background:var(--acc);color:#fff}
  #nav a.hit{color:var(--hit);font-weight:700}
  #nav a.hit.cur{color:#fff}
  #stage{flex:1;overflow-y:auto;padding:20px 26px 60vh}
  .slide{position:relative;margin:0 auto 26px;max-width:1280px}
  .slide img{display:block;width:100%;height:auto;background:#fff;border-radius:6px;
    box-shadow:0 4px 18px rgba(0,0,0,.45);user-select:none;-webkit-user-drag:none}
  .slide canvas.fx{position:absolute;inset:0;width:100%;height:100%;pointer-events:none;z-index:1}
  .slide .ov{position:absolute;inset:0;z-index:2}
  .hotspot{position:absolute;border:1px solid transparent;cursor:move;touch-action:none}
  .hotspot:hover{border-color:rgba(79,156,249,.75);background:rgba(79,156,249,.06)}
  .hotspot.sel{border:2px solid var(--acc);background:rgba(79,156,249,.10);z-index:5}
  .hotspot .grip{position:absolute;right:-7px;bottom:-7px;width:13px;height:13px;border-radius:3px;
    background:var(--acc);border:2px solid #14161a;cursor:nwse-resize;display:none}
  .hotspot.sel .grip{display:block}
  .hotspot.locked{pointer-events:none}
  .hotspot.locked .grip{display:none}
  .inline-edit{position:absolute;z-index:8;background:rgba(255,255,255,.97);color:#111;
    border:2px solid var(--acc);border-radius:4px;padding:1px 2px;margin:0;resize:none;
    overflow:auto;line-height:1.22;box-shadow:0 0 0 3px rgba(79,156,249,.25);outline:none;
    white-space:pre-wrap}
  .slide .pno{position:absolute;top:-9px;left:12px;padding:1px 8px;border-radius:10px;font-size:11px;
    background:var(--panel);border:1px solid var(--line);color:var(--dim);z-index:6}
  .slide.changed .pno{background:rgba(52,199,123,.18);border-color:var(--hit);color:var(--hit)}
  .slide.changed img{box-shadow:0 0 0 2px var(--hit),0 4px 18px rgba(0,0,0,.45)}
  #empty{max-width:520px;margin:18vh auto;text-align:center;color:var(--dim);font-size:14px;line-height:2}
  #panel{width:300px;flex:none;background:var(--panel);border-left:1px solid var(--line);
    overflow-y:auto;padding:12px 14px;display:flex;flex-direction:column;gap:10px;font-size:12px}
  #panel .ph{font-size:13px;font-weight:700;color:var(--fg)}
  #panel .ph2{margin-top:6px;font-size:12px;font-weight:700;color:var(--fg);display:flex;gap:6px;align-items:baseline}
  #selInfo{line-height:1.6}
  #textEdit{width:100%;min-height:84px;resize:vertical;background:#12151a;color:var(--fg);
    border:1px solid #39414d;border-radius:6px;padding:6px 8px;font-size:12px;
    font-family:"Microsoft YaHei",monospace;line-height:1.5}
  #textEdit:disabled{opacity:.55}
  #fmtBox{display:flex;flex-direction:column;gap:6px}
  #fmtBox input[type=number]{width:54px;background:#12151a;color:var(--fg);border:1px solid #39414d;
    border-radius:5px;padding:3px 5px;font-size:12px;font-family:inherit}
  #fmtBox input[type=color]{width:30px;height:24px;padding:0;border:1px solid #39414d;border-radius:5px;
    background:#12151a;cursor:pointer}
  #fmtBox button{padding:3px 8px}
  #fmtBox button.on{background:var(--acc);border-color:var(--acc);color:#fff}
  #fmtBox select{background:#12151a;color:var(--fg);border:1px solid #39414d;border-radius:5px;
    padding:3px 5px;font-size:12px;font-family:inherit}
  .row{display:flex;gap:8px;align-items:center;flex-wrap:wrap}
  .hint{line-height:1.7}
  #objList{display:flex;flex-direction:column;gap:3px}
  .obj{padding:4px 6px;border-radius:5px;cursor:pointer;white-space:nowrap;overflow:hidden;
    text-overflow:ellipsis;color:var(--fg);border:1px solid transparent}
  .obj:hover{background:#262b34}
  .obj.sel{background:rgba(79,156,249,.18);border-color:var(--acc)}
  .obj .k{display:inline-block;width:18px;color:var(--dim);font-size:11px}
  .obj .lk{display:inline-block;width:17px;cursor:pointer;opacity:.85;user-select:none}
  .obj.locked{opacity:.55}
  .obj.locked .lk{opacity:1}
  #tblBox{display:flex;flex-direction:column;gap:3px}
  .trow{display:flex;gap:3px}
  .tcell{flex:1;min-width:0;background:#12151a;color:var(--fg);border:1px solid #39414d;
    border-radius:4px;padding:2px 4px;font-size:11px;font-family:inherit}
  .tcell.tcur{border-color:var(--acc)}
  #grpBox{display:flex;flex-direction:column;gap:4px}
  .gtext{width:100%;min-height:40px;background:#12151a;color:var(--fg);border:1px solid #39414d;
    border-radius:5px;padding:4px 6px;font-size:12px;font-family:inherit;resize:vertical}
  #toast{position:fixed;right:22px;bottom:22px;padding:8px 14px;border-radius:8px;font-size:13px;
    background:#20252d;border:1px solid var(--line);color:var(--fg);opacity:0;transform:translateY(8px);
    transition:opacity .2s,transform .2s;pointer-events:none;z-index:20}
  #toast.show{opacity:1;transform:none}
</style>
</head>
<body>
<div id="top">
  <span id="dot"></span>
  <b id="fname">加载中…</b>
  <span id="meta" class="m"></span>
  <button id="undoBtn" disabled title="撤销上一次网页里的修改">撤销</button>
  <span id="err"></span>
  <span id="time"></span>
</div>
<div id="wrap">
  <nav id="nav"></nav>
  <main id="stage"><div id="empty">正在等待第一次渲染…<br><span class="m">（修改 pptx 后这里会自动刷新）</span></div></main>
  <aside id="panel">
    <div class="ph">编辑</div>
    <div id="selInfo" class="m"></div>
    <div class="row">
      <button id="delShape" class="danger" disabled>删除</button>
      <button id="lockShape" disabled>锁定</button>
      <button id="copyShape" disabled>复制</button>
    </div>
    <div class="row">
      <button id="addText">＋文本框</button>
      <button id="addRect">＋矩形</button>
      <button id="replaceImg" style="display:none">替换图片</button>
      <input id="imgFile" type="file" accept="image/*" style="display:none">
    </div>
    <div class="row">
      <button class="zo" data-dir="top" disabled>置顶</button>
      <button class="zo" data-dir="up" disabled>上移</button>
      <button class="zo" data-dir="down" disabled>下移</button>
      <button class="zo" data-dir="bottom" disabled>置底</button>
    </div>
    <div class="row" id="alignRow" style="display:none">
      <button class="aln" data-a="left">左</button>
      <button class="aln" data-a="hcenter">横中</button>
      <button class="aln" data-a="right">右</button>
      <button class="aln" data-a="top">顶</button>
      <button class="aln" data-a="vcenter">纵中</button>
      <button class="aln" data-a="bottom">底</button>
    </div>
    <div id="textBox" style="display:none">
      <textarea id="textEdit" spellcheck="false"></textarea>
      <div class="row" style="margin-top:6px">
        <button id="applyText" class="primary" disabled>应用文字</button>
      </div>
    </div>
    <div id="fmtBox" style="display:none">
      <div class="row">
        <span class="m">字号</span>
        <button id="fsizeDown" title="减小字号">−</button>
        <input id="fsize" type="number" min="6" max="400" step="1">
        <button id="fsizeUp" title="增大字号">＋</button>
        <button id="fBold" title="加粗"><b>B</b></button>
        <button id="fItalic" title="斜体"><i>I</i></button>
        <input id="fcolor" type="color" title="文字颜色">
      </div>
      <div class="row">
        <span class="m">字体</span>
        <select id="ffont"></select>
      </div>
      <div class="row">
        <span class="m">对齐</span>
        <button class="al" data-align="LEFT" title="左对齐">左</button>
        <button class="al" data-align="CENTER" title="居中">中</button>
        <button class="al" data-align="RIGHT" title="右对齐">右</button>
      </div>
    </div>
    <div id="tblBox" style="display:none"></div>
    <div id="grpBox" style="display:none"></div>
    <div class="ph2">页面 <span id="pageLabel" class="m"></span></div>
    <div class="row">
      <button id="pageAdd">＋新页</button>
      <button id="pageUp">上移</button>
      <button id="pageDown">下移</button>
      <button id="pageDel" class="danger">删本页</button>
    </div>
    <div class="ph2">本页对象 <span id="curSlideLabel" class="m"></span></div>
    <div id="objList"></div>
  </aside>
</div>
<div id="toast"></div>
<script>
const $ = id => document.getElementById(id);
let lastRender = null;
let buildSeq = 0;
let curSlide = 1;
let shapesBySlide = {};
let selected = null;   // {slide, i} 主选中（最近点的那个）
let selSet = [];       // 多选：全部选中的对象 [{slide, i}]
let drag = null;
let pollTimer = null;
const ghosts = {};      // slideNo -> [幽灵图层...]（拖动时的零延迟预览）
let inlineEdit = null;  // 页面内就地编辑 {slide, i, ta, sec, s}
let tableCell = {r: 0, c: 0};   // 当前正在编辑的表格单元格（格式按钮作用于它）

function pad(n){ return n < 10 ? '0' + n : '' + n; }
function r2(v){ return Math.round(v * 100) / 100; }
function esc(t){ return String(t).replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c])); }
function toast(msg){
  const t = $('toast'); t.textContent = msg; t.classList.add('show');
  clearTimeout(t._h); t._h = setTimeout(() => t.classList.remove('show'), 2600);
}

function updateChrome(st){
  $('fname').textContent = st.name || '（未找到 pptx）';
  $('meta').textContent = st.ready ? ('共 ' + st.slides + ' 页') : '';
  const dot = $('dot');
  dot.className = st.rendering ? 'busy' : (st.ready ? 'on' : '');
  $('err').textContent = st.error || '';
  $('time').textContent = (st.rendering ? '正在渲染…' : '') +
      (st.updated_at ? ('  上次更新 ' + st.updated_at) : '');
  $('undoBtn').disabled = !(st.undo > 0);
}

/* ---------- 构建页面 ---------- */
function build(st, keepScroll){
  if (inlineEdit) finishInlineEdit(true);
  selSet = []; selected = null;
  if (curSlide > st.slides) curSlide = st.slides;
  const stage = $('stage'), nav = $('nav');
  const sy = stage.scrollTop;
  buildSeq++;
  const seq = buildSeq;
  shapesBySlide = {};
  for (const k in ghosts) delete ghosts[k];
  stage.innerHTML = ''; nav.innerHTML = '';
  const hits = new Set(st.changed || []);
  for (let i = 1; i <= st.slides; i++) {
    const sec = document.createElement('section');
    sec.className = 'slide' + (hits.has(i) ? ' changed' : '');
    sec.id = 'p' + i;
    const img = document.createElement('img');
    img.src = '/slides/' + st.render_id + '/s' + pad(i) + '.png';
    img.alt = '第' + i + '页';
    img.onerror = () => { img.src = '/slides/' + st.render_id + '/s' + pad(i) + '.png?r=' + Date.now(); };
    const cv = document.createElement('canvas');
    cv.className = 'fx';
    const ov = document.createElement('div');
    ov.className = 'ov';
    ov.addEventListener('pointerdown', ev => {
      if (ev.target.closest && ev.target.closest('.hotspot')) return;
      clearSelection();   // 点页面空白处 = 取消选中
    });
    const tag = document.createElement('div');
    tag.className = 'pno';
    tag.textContent = i + (hits.has(i) ? ' · 已更新' : '');
    sec.append(img, cv, ov, tag);
    stage.append(sec);
    const a = document.createElement('a');
    a.href = '#p' + i; a.textContent = i;
    if (hits.has(i)) a.classList.add('hit');
    a.onclick = ev => { ev.preventDefault(); sec.scrollIntoView({block:'start'}); };
    nav.append(a);
    attachOverlay(sec, ov, i, seq);
  }
  if (keepScroll) requestAnimationFrame(() => { stage.scrollTop = sy; updateCurSlide(); });
  updatePanel();
  setTimeout(updateCurSlide, 0);
}

async function attachOverlay(sec, ov, slideNo, seq){
  let data;
  try {
    const r = await fetch('/api/shapes?slide=' + slideNo, {cache:'no-store'});
    data = await r.json();
  } catch (e) { return; }
  if (seq !== buildSeq) return;           // 页面已重建，丢弃旧结果
  if (!data || !data.shapes) return;
  shapesBySlide[slideNo] = data;
  ov.innerHTML = '';
  data.shapes.forEach(s => {
    const h = document.createElement('div');
    h.className = 'hotspot';
    h.dataset.i = s.i;
    h.style.left = (s.x / data.width * 100) + '%';
    h.style.top = (s.y / data.height * 100) + '%';
    h.style.width = Math.max(0.2, s.w / data.width * 100) + '%';
    h.style.height = Math.max(0.2, s.h / data.height * 100) + '%';
    h.title = s.name || '';
    const g = document.createElement('div');
    g.className = 'grip';
    h.append(g);
    if (s.locked) {
      h.classList.add('locked');          // 锁定：页面里选不中（pointer-events:none）
    } else {
      h.addEventListener('pointerdown', ev => onHotDown(ev, slideNo, s.i, h, false));
      g.addEventListener('pointerdown', ev => onHotDown(ev, slideNo, s.i, h, true));
      if (s.editable) {
        h.addEventListener('dblclick', ev => {
          ev.preventDefault(); ev.stopPropagation();
          startInlineEdit(slideNo, s.i);
        });
      }
    }
    ov.append(h);
  });
  applySelectionStyles();
  if (curSlide === slideNo) { renderObjList(); updatePanel(); }
}

/* ---------- 选中（支持 Shift 多选，可跨页） ---------- */
function selectShape(slideNo, i, additive){
  if (additive) {
    const k = selSet.findIndex(e => e.slide === slideNo && e.i === i);
    if (k >= 0) selSet.splice(k, 1);
    else selSet.push({slide: slideNo, i: i});
  } else {
    selSet = [{slide: slideNo, i: i}];
    tableCell = {r: 0, c: 0};
  }
  selected = selSet.length ? selSet[selSet.length - 1] : null;
  applySelectionStyles();
  updatePanel();
  renderObjList();
}
function clearSelection(){
  if (!selSet.length && !selected) return;
  selSet = []; selected = null;
  applySelectionStyles();
  updatePanel();
  renderObjList();
}
function applySelectionStyles(){
  document.querySelectorAll('.hotspot.sel').forEach(e => e.classList.remove('sel'));
  for (const e of selSet) {
    const sec = document.getElementById('p' + e.slide);
    if (!sec) continue;
    const el = sec.querySelector('.hotspot[data-i="' + e.i + '"]');
    if (el) el.classList.add('sel');
  }
}
function renderTableBox(s){
  const box = $('tblBox'); box.innerHTML = '';
  const t = s.table;
  if (tableCell.r >= t.rows) tableCell.r = Math.max(0, t.rows - 1);
  if (tableCell.c >= t.cols) tableCell.c = Math.max(0, t.cols - 1);
  const ops = document.createElement('div'); ops.className = 'row';
  [['＋行','table_add_row'], ['－行','table_del_row'], ['＋列','table_add_col'], ['－列','table_del_col']].forEach(([lab, op]) => {
    const b = document.createElement('button'); b.textContent = lab;
    b.onclick = () => postEdit({op: op, slide: selected.slide, i: s.i});
    ops.append(b);
  });
  box.append(ops);
  for (let r = 0; r < t.rows; r++) {
    const row = document.createElement('div'); row.className = 'trow';
    for (let c = 0; c < t.cols; c++) {
      const inp = document.createElement('input');
      inp.className = 'tcell' + (r === tableCell.r && c === tableCell.c ? ' tcur' : '');
      inp.value = t.cells[r][c];
      inp.onfocus = () => {
        tableCell = {r: r, c: c};
        document.querySelectorAll('#tblBox .tcell').forEach(x => x.classList.remove('tcur'));
        inp.classList.add('tcur');
        refreshFmtUI(s);
      };
      inp.onchange = () => {
        t.cells[r][c] = inp.value;
        postEdit({op:'table_cell', slide: selected.slide, i: s.i, r: r, c: c, text: inp.value});
      };
      row.append(inp);
    }
    box.append(row);
  }
}
function renderGroupBox(s){
  const box = $('grpBox'); box.innerHTML = '';
  const b = document.createElement('button');
  b.textContent = '取消组合';
  b.onclick = () => {
    const sl = selected ? selected.slide : curSlide;
    selSet = []; selected = null;
    applySelectionStyles(); updatePanel();
    postEdit({op:'ungroup', slide: sl, i: s.i});
  };
  box.append(b);
  (s.children || []).forEach(ch => {
    const ta = document.createElement('textarea');
    ta.className = 'gtext';
    ta.value = ch.text;
    ta.onchange = () => {
      ch.text = ta.value;
      postEdit({op:'group_text', slide: selected.slide, i: s.i, ci: ch.ci, text: ta.value});
    };
    box.append(ta);
  });
}
function updatePanel(){
  const info = $('selInfo'), tb = $('textBox'), ta = $('textEdit'), btn = $('applyText');
  const fmt = $('fmtBox'), del = $('delShape'), lock = $('lockShape'), copy = $('copyShape'), rep = $('replaceImg');
  const alignRow = $('alignRow'), tblBox = $('tblBox'), grpBox = $('grpBox');
  const zbtns = document.querySelectorAll('#panel .zo');
  const n = selSet.length;
  if (!n) {
    info.textContent = '';
    tb.style.display = 'none'; fmt.style.display = 'none';
    tblBox.style.display = 'none'; grpBox.style.display = 'none';
    del.disabled = true; lock.disabled = true; copy.disabled = true;
    rep.style.display = 'none'; alignRow.style.display = 'none';
    zbtns.forEach(b => b.disabled = true);
    return;
  }
  if (n > 1) {
    info.textContent = '已选 ' + n + ' 个对象';
    tb.style.display = 'none'; fmt.style.display = 'none';
    tblBox.style.display = 'none'; grpBox.style.display = 'none';
    del.disabled = false; lock.disabled = true; copy.disabled = true;
    rep.style.display = 'none'; alignRow.style.display = 'flex';
    zbtns.forEach(b => b.disabled = true);
    return;
  }
  alignRow.style.display = 'none';
  const data = shapesBySlide[selected.slide];
  if (!data) return;
  const s = data.shapes.find(x => x.i === selected.i);
  if (!s) return;
  const kindName = {picture:'图片', text:'文字', table:'表格', group:'组合'}[s.kind] || '对象';
  info.textContent = '第 ' + selected.slide + ' 页 · ' + kindName + ' · ' + (s.name || '');
  if (s.editable || (s.text && s.text.length)) {
    tb.style.display = 'block';
    if (document.activeElement !== ta) ta.value = s.text;
    ta.disabled = !s.editable;
    btn.disabled = !s.editable;
  } else {
    tb.style.display = 'none';
  }
  refreshFmtUI(s);
  if (s.kind === 'table' && s.table) { tblBox.style.display = 'flex'; renderTableBox(s); } else tblBox.style.display = 'none';
  if (s.kind === 'group' && s.children) { grpBox.style.display = 'flex'; renderGroupBox(s); } else grpBox.style.display = 'none';
  rep.style.display = (s.kind === 'picture') ? 'inline-block' : 'none';
  del.disabled = false; lock.disabled = false; copy.disabled = false;
  zbtns.forEach(b => b.disabled = false);
}

/* ---------- 删除对象 ---------- */
async function deleteSelected(){
  if (!selSet.length) return;
  const bySlide = {};
  for (const e of selSet) (bySlide[e.slide] = bySlide[e.slide] || []).push(e.i);
  selSet = []; selected = null;
  updatePanel();
  renderObjList();
  for (const sl of Object.keys(bySlide)) {
    const slideNo = parseInt(sl, 10);
    const idxs = bySlide[sl];
    const sec = document.getElementById('p' + slideNo);
    for (const idx of idxs) {
      const hel = sec && sec.querySelector('.hotspot[data-i="' + idx + '"]');
      if (hel) hel.remove();
    }
    if (idxs.length === 1) await postEdit({op:'delete', slide: slideNo, i: idxs[0]});
    else await postEdit({op:'delete_many', slide: slideNo, indices: idxs});
  }
}
$('delShape').onclick = deleteSelected;

/* ---------- 锁定 / 解锁（锁定后页面里选不中；列表左侧 🔒 可解锁） ---------- */
async function toggleLock(slideNo, idx, locked){
  const data = shapesBySlide[slideNo];
  const s = data && data.shapes.find(x => x.i === idx);
  if (!s) return;
  try {
    const r = await fetch('/api/lock', {method:'POST', headers:{'Content-Type':'application/json'},
      body: JSON.stringify({slide: slideNo, i: idx, locked: locked})});
    const j = await r.json();
    if (!j.ok) { toast('锁定失败：' + (j.error || '未知错误')); return; }
  } catch (e) { toast('请求失败：' + e); return; }
  s.locked = locked;
  if (locked) selSet = selSet.filter(e => !(e.slide === slideNo && e.i === idx));
  selected = selSet.length ? selSet[selSet.length - 1] : null;
  applySelectionStyles();
  updatePanel();
  renderObjList();
  const sec = document.getElementById('p' + slideNo);
  if (sec) attachOverlay(sec, sec.querySelector('.ov'), slideNo, buildSeq);
}
function lockSelected(){
  if (!selected) return;
  toggleLock(selected.slide, selected.i, true);
}
$('lockShape').onclick = lockSelected;

/* ---------- 层级 / 复制 / 新增 / 替换图片 / 多选对齐 / 页面操作 ---------- */
document.querySelectorAll('#panel .zo').forEach(b => {
  b.onclick = async () => {
    if (!selected) return;
    const sl = selected.slide, ii = selected.i, dir = b.dataset.dir;
    selSet = []; selected = null;
    applySelectionStyles(); updatePanel();
    await postEdit({op:'zorder', slide: sl, i: ii, dir: dir});
  };
});
$('copyShape').onclick = async () => {
  if (!selected) return;
  const sl = selected.slide, ii = selected.i;
  selSet = []; selected = null;
  applySelectionStyles(); updatePanel();
  await postEdit({op:'copy', slide: sl, i: ii});
};
function slideDims(){
  const d = shapesBySlide[curSlide];
  return {w: (d && d.width) || 960, h: (d && d.height) || 540};
}
$('addText').onclick = () => {
  const {w, h} = slideDims();
  selSet = []; selected = null;
  applySelectionStyles(); updatePanel();
  postEdit({op:'add_text', slide: curSlide, x: Math.round((w - 240) / 2), y: Math.round((h - 50) / 2),
            w: 240, h: 50, text: '文本'});
};
$('addRect').onclick = () => {
  const {w, h} = slideDims();
  selSet = []; selected = null;
  applySelectionStyles(); updatePanel();
  postEdit({op:'add_rect', slide: curSlide, x: Math.round((w - 200) / 2), y: Math.round((h - 80) / 2),
            w: 200, h: 80});
};
$('replaceImg').onclick = () => $('imgFile').click();
$('imgFile').onchange = () => {
  const f = $('imgFile').files && $('imgFile').files[0];
  $('imgFile').value = '';
  if (!f || !selected) return;
  const sl = selected.slide, ii = selected.i;
  const fr = new FileReader();
  fr.onload = () => postEdit({op:'replace_image', slide: sl, i: ii, data: String(fr.result || '')});
  fr.readAsDataURL(f);
};
function alignSelected(mode){
  if (selSet.length < 2) return;
  const bySlide = {};
  for (const e of selSet) (bySlide[e.slide] = bySlide[e.slide] || []).push(e.i);
  for (const sl of Object.keys(bySlide)) {
    const slideNo = parseInt(sl, 10);
    const data = shapesBySlide[slideNo]; if (!data) continue;
    const items = bySlide[sl].map(i => data.shapes.find(x => x.i === i)).filter(Boolean);
    if (items.length < 2) continue;
    const minX = Math.min(...items.map(s => s.x)), maxX = Math.max(...items.map(s => s.x + s.w));
    const minY = Math.min(...items.map(s => s.y)), maxY = Math.max(...items.map(s => s.y + s.h));
    const upd = [];
    const sec = document.getElementById('p' + slideNo);
    for (const s of items) {
      if (mode === 'left') s.x = minX;
      else if (mode === 'right') s.x = maxX - s.w;
      else if (mode === 'hcenter') s.x = (minX + maxX) / 2 - s.w / 2;
      else if (mode === 'top') s.y = minY;
      else if (mode === 'bottom') s.y = maxY - s.h;
      else if (mode === 'vcenter') s.y = (minY + maxY) / 2 - s.h / 2;
      s.x = r2(s.x); s.y = r2(s.y);
      upd.push({i: s.i, x: s.x, y: s.y, w: s.w, h: s.h});
      const hel = sec && sec.querySelector('.hotspot[data-i="' + s.i + '"]');
      if (hel) {
        hel.style.left = (s.x / data.width * 100) + '%';
        hel.style.top = (s.y / data.height * 100) + '%';
      }
    }
    postEdit({op:'geom_many', slide: slideNo, items: upd});
  }
}
document.querySelectorAll('#panel .aln').forEach(b => { b.onclick = () => alignSelected(b.dataset.a); });

async function pageOp(op, extra){
  selSet = []; selected = null;
  applySelectionStyles(); updatePanel();
  await postEdit(Object.assign({op: op, slide: curSlide}, extra || {}));
}
$('pageAdd').onclick = () => { selSet = []; selected = null; postEdit({op:'page_add', slide: curSlide}); };
$('pageUp').onclick = () => pageOp('page_move', {dir:'up'});
$('pageDown').onclick = () => pageOp('page_move', {dir:'down'});
$('pageDel').onclick = () => pageOp('page_delete', {});

/* ---------- 双击文字对象：就地改字（不用去右侧面板） ---------- */
function startInlineEdit(slideNo, i){
  if (inlineEdit) finishInlineEdit(true);
  const data = shapesBySlide[slideNo];
  if (!data) return;
  const s = data.shapes.find(x => x.i === i);
  if (!s || !s.editable || s.locked) return;
  const sec = document.getElementById('p' + slideNo);
  if (!sec) return;
  selectShape(slideNo, i);
  const ta = document.createElement('textarea');
  ta.className = 'inline-edit';
  ta.spellcheck = false;
  ta.value = s.text;
  ta.style.left = (s.x / data.width * 100) + '%';
  ta.style.top = (s.y / data.height * 100) + '%';
  ta.style.width = Math.max(6, s.w / data.width * 100) + '%';
  ta.style.height = Math.max(4, s.h / data.height * 100) + '%';
  const img = sec.querySelector('img');
  const ratio = (img && img.getBoundingClientRect().width ? img.getBoundingClientRect().width : 800) / data.width;
  const p0 = (s.para || [])[0] || {};
  const r0 = (p0.runs || [])[0] || { size: 18, bold: false, italic: false, color: [0, 0, 0], font: null };
  const fam = r0.font || 'Microsoft YaHei';
  ta.style.fontSize = Math.max(10, (r0.size || 18) * ratio) + 'px';
  ta.style.fontFamily = '"' + fam + '","Microsoft YaHei","Arial",sans-serif';
  ta.style.fontWeight = r0.bold ? '700' : '400';
  ta.style.fontStyle = r0.italic ? 'italic' : 'normal';
  ta.style.color = rgbOf(r0.color || [0, 0, 0]);
  const al = p0.align || 'LEFT';
  ta.style.textAlign = al === 'CENTER' ? 'center' : (al === 'RIGHT' ? 'right' : 'left');
  sec.append(ta);
  inlineEdit = { slide: slideNo, i: i, ta: ta, sec: sec };
  ta.focus();
  ta.select();
  ta.addEventListener('keydown', ev => {
    if (ev.key === 'Escape') { ev.preventDefault(); ev.stopPropagation(); cancelInlineEdit(); }
    else if (ev.key === 'Enter' && (ev.ctrlKey || ev.metaKey)) { ev.preventDefault(); ev.stopPropagation(); finishInlineEdit(true); }
    else if ((ev.ctrlKey || ev.metaKey) && (ev.key || '').toLowerCase() === 's') { ev.preventDefault(); ev.stopPropagation(); finishInlineEdit(true); }
    else ev.stopPropagation();
  });
  ta.addEventListener('blur', () => { if (inlineEdit && inlineEdit.ta === ta) finishInlineEdit(true); });
}
function cancelInlineEdit(){
  if (!inlineEdit) return;
  const ta = inlineEdit.ta;
  inlineEdit = null;
  ta.remove();
}
function finishInlineEdit(commit){
  const ed = inlineEdit;
  if (!ed) return;
  inlineEdit = null;
  const val = ed.ta.value;
  ed.ta.remove();
  if (!commit) return;
  const data = shapesBySlide[ed.slide];
  const s = data && data.shapes.find(x => x.i === ed.i);
  if (!s || val === s.text) return;
  s.text = val;
  const rp = $('textEdit');
  if (document.activeElement !== rp) rp.value = val;
  fmtSel = null;
  postEdit({op:'text', slide: ed.slide, i: ed.i, text: val});
}

/* ---------- 文字格式：字号 / 加粗 / 斜体 / 颜色 / 对齐（支持选中部分文字 = 富文本） ---------- */
let fmtSel = null;   // 最近一次在文本框里的非空选区 {start,end}
function allRuns(s){
  const runs = [];
  for (const p of (s.para || [])) for (const r of (p.runs || [])) runs.push(r);
  return runs;
}
function runAtOffset(s, off){
  let pos = 0;
  for (const p of (s.para || [])) {
    for (const r of (p.runs || [])) {
      const n = (r.text || '').length;
      if (n > 0 && off >= pos && off < pos + n) return r;
      pos += n;
    }
    pos += 1;
  }
  return null;
}
function paraAtOffset(s, off){
  let pos = 0;
  const ps = s.para || [];
  for (const p of ps) {
    const n = (p.runs || []).reduce((a, r) => a + (r.text || '').length, 0);
    if (off >= pos && off <= pos + n) return p;
    pos += n + 1;
  }
  return ps[0] || null;
}
function runsIntersecting(s, a, b){
  const out = [];
  let pos = 0;
  for (const p of (s.para || [])) {
    for (const r of (p.runs || [])) {
      const n = (r.text || '').length;
      if (n > 0 && pos + n > a && pos < b) out.push(r);
      pos += n;
    }
    pos += 1;
  }
  return out;
}
function currentSelRange(){
  const ta = $('textEdit');
  if (document.activeElement === ta && ta.selectionEnd > ta.selectionStart)
    return [ta.selectionStart, ta.selectionEnd];
  if (fmtSel && fmtSel.end > fmtSel.start) return [fmtSel.start, fmtSel.end];
  return null;
}
function tableCellPara(s){
  const t = s.table;
  const r = Math.min(tableCell.r, t.rows - 1), c = Math.min(tableCell.c, t.cols - 1);
  const fmts = t.fmts || [];
  return (fmts[r] && fmts[r][c]) || [];
}
function refreshFmtUI(s){
  const fb = $('fmtBox');
  const canFmt = s && (s.editable || (s.kind === 'table' && s.table));
  if (!canFmt) { fb.style.display = 'none'; return; }
  fb.style.display = 'flex';
  const ta = $('textEdit');
  let runs, r0, al, sel = null, selRuns;
  if (s.kind === 'table' && s.table) {
    const paras = tableCellPara(s);
    runs = [];
    for (const p of paras) for (const rr of (p.runs || [])) runs.push(rr);
    r0 = runs[0] || { size: 18, bold: false, italic: false, color: [0, 0, 0], font: null };
    al = (((paras[0] || {}).align) || 'LEFT');
    selRuns = runs;
  } else {
    runs = allRuns(s);
    r0 = runs[0] || { size: 18, bold: false, italic: false, color: [0, 0, 0], font: null };
    al = ((s.para || [])[0] || {}).align || 'LEFT';
    if (ta.value === s.text) {
      sel = currentSelRange();
      const anchor = sel ? sel[0] : (document.activeElement === ta ? ta.selectionStart : -1);
      if (anchor >= 0) {
        const rr = runAtOffset(s, anchor); if (rr) r0 = rr;
        const pp = paraAtOffset(s, anchor); if (pp) al = pp.align || 'LEFT';
      }
    }
    selRuns = (sel && ta.value === s.text) ? runsIntersecting(s, sel[0], sel[1]) : runs;
  }
  const fs = $('fsize');
  if (document.activeElement !== fs) fs.value = Math.round(r0.size || 18);
  $('fBold').classList.toggle('on', selRuns.length > 0 && selRuns.every(r => r.bold));
  $('fItalic').classList.toggle('on', selRuns.length > 0 && selRuns.every(r => r.italic));
  const col = r0.color || [0, 0, 0];
  $('fcolor').value = '#' + col.map(v => (v || 0).toString(16).padStart(2, '0')).join('');
  initFontSelect();
  const fsel = $('ffont');
  const fname = r0.font || '';
  if (fname && ![...fsel.options].some(o => o.value === fname)) {
    const o = document.createElement('option'); o.value = fname; o.textContent = fname; fsel.append(o);
  }
  if (document.activeElement !== fsel) fsel.value = fname;
  document.querySelectorAll('#fmtBox .al').forEach(b => b.classList.toggle('on', b.dataset.align === al));
}
function initFontSelect(){
  const sel = $('ffont');
  if (sel.options.length) return;
  const opts = [['', '（默认）'], ['Microsoft YaHei', '微软雅黑'], ['SimHei', '黑体'], ['SimSun', '宋体'],
                ['KaiTi', '楷体'], ['FangSong', '仿宋'], ['DengXian', '等线'],
                ['Arial', 'Arial'], ['Calibri', 'Calibri'], ['Times New Roman', 'Times New Roman']];
  for (const [v, t] of opts) {
    const o = document.createElement('option'); o.value = v; o.textContent = t; sel.append(o);
  }
  sel.onchange = () => { if (sel.value) applyFormat({ font: sel.value }); };
}
function fmtShape(){
  if (!selected) return null;
  const data = shapesBySlide[selected.slide];
  const s = data && data.shapes.find(x => x.i === selected.i);
  return (s && (s.editable || (s.kind === 'table' && s.table))) ? s : null;
}
function targetRuns(s){
  if (s.kind === 'table' && s.table) {
    const out = [];
    for (const p of tableCellPara(s)) for (const r of (p.runs || [])) out.push(r);
    return out;
  }
  const ta = $('textEdit');
  if (ta.value === s.text) {
    const sel = currentSelRange();
    if (sel) {
      const rs = runsIntersecting(s, sel[0], sel[1]);
      if (rs.length) return rs;
    }
  }
  return allRuns(s);
}
async function applyFormat(fields){
  const s = fmtShape();
  if (!s) return;
  if (s.kind === 'table' && s.table) {
    const r = Math.min(tableCell.r, s.table.rows - 1), c = Math.min(tableCell.c, s.table.cols - 1);
    postEdit({op:'table_format', slide: selected.slide, i: s.i, r: r, c: c, fields: fields});
    for (const p of tableCellPara(s)) {
      if (fields.align) p.align = fields.align;
      for (const rr of (p.runs || [])) {
        if (fields.size) rr.size = fields.size;
        if ('bold' in fields) rr.bold = fields.bold;
        if ('italic' in fields) rr.italic = fields.italic;
        if (fields.color) rr.color = fields.color;
        if (fields.font) rr.font = fields.font;
      }
    }
    refreshFmtUI(s);
    return;
  }
  const ta = $('textEdit');
  if (ta.value !== s.text) await flushPanelText();   // 文字还没保存：先落盘，选区偏移才对得上
  let range = null;
  if (ta.value === s.text) range = currentSelRange();
  const payload = {op:'format', slide: selected.slide, i: selected.i, fields: fields};
  if (range) { payload.start = range[0]; payload.end = range[1]; }
  postEdit(payload);
  if (!range) {                           // 整对象：本地先更新，面板立即反映
    for (const p of (s.para || [])) {
      if (fields.align) p.align = fields.align;
      for (const r of (p.runs || [])) {
        if (fields.size) r.size = fields.size;
        if ('bold' in fields) r.bold = fields.bold;
        if ('italic' in fields) r.italic = fields.italic;
        if (fields.color) r.color = fields.color;
        if (fields.font) r.font = fields.font;
      }
    }
  }
  refreshFmtUI(s);
}
function hexToRgb(h){
  h = String(h).replace('#', '');
  return [parseInt(h.slice(0, 2), 16), parseInt(h.slice(2, 4), 16), parseInt(h.slice(4, 6), 16)];
}
function curFontSize(){
  const v = parseFloat($('fsize').value);
  return (isFinite(v) && v > 0) ? v : 18;
}
$('fsizeUp').onclick = () => applyFormat({ size: Math.min(400, curFontSize() + 2) });
$('fsizeDown').onclick = () => applyFormat({ size: Math.max(6, curFontSize() - 2) });
$('fsize').onchange = () => {
  const v = parseFloat($('fsize').value);
  if (isFinite(v) && v >= 6) applyFormat({ size: v });
};
$('fBold').onclick = () => {
  const s = fmtShape(); if (!s) return;
  const runs = targetRuns(s);
  const all = runs.length > 0 && runs.every(r => r.bold);
  applyFormat({ bold: !all });
};
$('fItalic').onclick = () => {
  const s = fmtShape(); if (!s) return;
  const runs = targetRuns(s);
  const all = runs.length > 0 && runs.every(r => r.italic);
  applyFormat({ italic: !all });
};
$('fcolor').onchange = () => applyFormat({ color: hexToRgb($('fcolor').value) });
document.querySelectorAll('#fmtBox .al').forEach(b => {
  b.onclick = () => applyFormat({ align: b.dataset.align });
});
// 点格式按钮时不要把文本框里的选区弄丢
document.querySelectorAll('#fmtBox button').forEach(b => {
  b.addEventListener('mousedown', ev => ev.preventDefault());
});
// 记录/清除文本框选区：点 fmtBox 之外则作废；点别处时结束就地编辑并自动保存右侧文字
document.addEventListener('mousedown', ev => {
  if (inlineEdit && ev.target !== inlineEdit.ta) finishInlineEdit(true);
  const ta = $('textEdit');
  if (ev.target !== ta && document.activeElement === ta) flushPanelText();
  const inBox = ev.target === ta || (ev.target.closest && ev.target.closest('#fmtBox'));
  if (inBox) {
    if (document.activeElement === ta && ta.selectionEnd > ta.selectionStart)
      fmtSel = { start: ta.selectionStart, end: ta.selectionEnd };
  } else {
    fmtSel = null;
  }
}, true);
$('textEdit').addEventListener('input', () => { fmtSel = null; });
$('textEdit').addEventListener('blur', () => { flushPanelText(); });
$('textEdit').addEventListener('select', () => {
  const ta = $('textEdit');
  fmtSel = (document.activeElement === ta && ta.selectionEnd > ta.selectionStart)
           ? { start: ta.selectionStart, end: ta.selectionEnd } : null;
  const s = fmtShape();
  if (s) refreshFmtUI(s);
});

/* ---------- 对象列表 ---------- */
function renderObjList(){
  const data = shapesBySlide[curSlide];
  $('curSlideLabel').textContent = '第 ' + curSlide + ' 页';
  const box = $('objList'); box.innerHTML = '';
  if (!data) return;
  const kind = {picture:'图', text:'文', table:'表', group:'组'};
  [...data.shapes].reverse().forEach(s => {
    const d = document.createElement('div');
    d.className = 'obj' + (s.locked ? ' locked' : '') +
      (selected && selected.slide === curSlide && selected.i === s.i ? ' sel' : '');
    const lk = document.createElement('span');
    lk.className = 'lk';
    lk.textContent = s.locked ? '🔒' : '🔓';
    lk.onclick = ev => { ev.stopPropagation(); toggleLock(curSlide, s.i, !s.locked); };
    d.append(lk);
    const k = document.createElement('span');
    k.className = 'k';
    k.textContent = kind[s.kind] || '·';
    d.append(k);
    const preview = (s.text || '').replace(/\n/g, ' / ').slice(0, 26) || s.name || '';
    d.append(document.createTextNode(preview));
    d.title = s.name || '';
    d.onclick = (ev) => {
      if (s.locked) return;
      selectShape(curSlide, s.i, ev.shiftKey);
      const sec = document.getElementById('p' + curSlide);
      const el = sec && sec.querySelector('.hotspot[data-i="' + s.i + '"]');
      if (el) el.scrollIntoView({block:'nearest', inline:'nearest'});
    };
    d.ondblclick = () => { if (!s.locked && s.editable) startInlineEdit(curSlide, s.i); };
    box.append(d);
  });
}

/* ---------- 幽灵图层：拖动时零延迟预览 ---------- */
function fxCanvas(sec){
  let c = sec.querySelector('canvas.fx');
  if (!c) {
    c = document.createElement('canvas');
    c.className = 'fx';
    sec.insertBefore(c, sec.querySelector('.ov'));
  }
  const img = sec.querySelector('img');
  const w = img.naturalWidth || 1920, h = img.naturalHeight || 1080;
  if (c.width !== w) { c.width = w; c.height = h; }
  return c;
}
function clearFx(sec){
  const c = sec && sec.querySelector('canvas.fx');
  if (c) c.getContext('2d').clearRect(0, 0, c.width, c.height);
}
const _probe = document.createElement('canvas');
_probe.width = 1; _probe.height = 1;
function sampleColor(img, x, y){
  try {
    const p = _probe.getContext('2d');
    p.clearRect(0, 0, 1, 1);
    p.drawImage(img, x, y, 1, 1, 0, 0, 1, 1);
    const d = p.getImageData(0, 0, 1, 1).data;
    return d[0] + ',' + d[1] + ',' + d[2];
  } catch (e) { return null; }
}
function rgbOf(a){ return 'rgb(' + a[0] + ',' + a[1] + ',' + a[2] + ')'; }
// 按 pptx 的文字属性自己在 canvas 上排一遍（只画这个对象，不会带上旁边对象的内容）
function textLayout(g, x, y, w, h){
  const ctx = g.ctx, sc = g.sc, s = g.s || {};
  const ml = (s.m_l != null ? s.m_l : 7.2) * sc, mr = (s.m_r != null ? s.m_r : 7.2) * sc;
  const mt = (s.m_t != null ? s.m_t : 3.6) * sc, mb = (s.m_b != null ? s.m_b : 3.6) * sc;
  const bx = x + ml, by = y + mt, bw = Math.max(1, w - ml - mr);
  const lines = [];
  for (const p of (s.para || [])) {
    const align = p.align || 'LEFT';
    let cur = [], curW = 0, maxSz = 0;
    const flush = () => {
      if (cur.length) { lines.push({ runs: cur, width: curW, size: maxSz, align }); cur = []; curW = 0; maxSz = 0; }
    };
    for (const r of (p.runs || [])) {
      const size = (r.size || 18) * sc;
      const font = (r.italic ? 'italic ' : '') + (r.bold ? 'bold ' : '') +
                   size.toFixed(1) + 'px "Microsoft YaHei","Arial",sans-serif';
      const col = r.color ? rgbOf(r.color) : 'rgb(0,0,0)';
      ctx.font = font;
      for (const ch of String(r.text)) {
        const cw = ctx.measureText(ch).width;
        if (curW + cw > bw && cur.length) flush();
        cur.push({ ch, font, col, cw, size });
        curW += cw; if (size > maxSz) maxSz = size;
      }
    }
    flush();
    if (!(p.runs || []).length) lines.push({ runs: [], width: 0, size: 18 * sc, align });
  }
  const totalH = lines.reduce((a, l) => a + l.size * 1.22, 0);
  let ty = by;
  if (s.anchor === 'MIDDLE') ty = y + (h - totalH) / 2;
  else if (s.anchor === 'BOTTOM') ty = y + h - mb - totalH;
  let maxW = 0;
  for (const l of lines) if (l.width > maxW) maxW = l.width;
  return { lines, bx, top: ty, bw, maxW, height: totalH };
}
function drawTextLines(g, L){
  const ctx = g.ctx;
  let ty = L.top;
  for (const l of L.lines) {
    let tx = L.bx;
    if (l.align === 'CENTER') tx = L.bx + (L.bw - l.width) / 2;
    else if (l.align === 'RIGHT') tx = L.bx + L.bw - l.width;
    for (const run of l.runs) {
      ctx.font = run.font;
      ctx.fillStyle = run.col;
      ctx.textBaseline = 'alphabetic';
      ctx.fillText(run.ch, tx, ty + run.size * 0.92);
      tx += run.cw;
    }
    ty += l.size * 1.22;
  }
}
function eraseSafe(data, s, er){
  // 擦除旧位置前检查：那块区域里有没有叠着别的可见对象，有就不擦（宁留旧影，不误擦邻居）
  for (const o of data.shapes) {
    if (o.i === s.i) continue;
    if (!(er.x < o.x + o.w && er.x + er.w > o.x && er.y < o.y + o.h && er.y + er.h > o.y)) continue;
    if (o.w >= 0.85 * data.width && o.h >= 0.85 * data.height) continue;   // 整页背景当平底
    if (o.i > s.i) return false;                 // 上面压着别的对象
    if (o.kind === 'picture' || o.kind === 'group' || o.kind === 'table') return false;
    if (o.kind === 'text' && (o.text || '').trim()) return false;
    if (o.kind === 'shape' && !o.fill) return false;
    if (o.kind === 'connector') return false;
  }
  return true;
}
function makeGhost(sec, data, s){
  if (s.kind === 'connector') return null;      // 连接线不做幽灵（画不准，交回真渲染）
  const img = sec.querySelector('img');
  if (!img || !img.naturalWidth) return null;
  const c = fxCanvas(sec);
  const W = c.width, H = c.height, sc = W / data.width;
  const ox = Math.round(s.x * sc), oy = Math.round(s.y * sc);
  const ow = Math.max(1, Math.round(s.w * sc)), oh = Math.max(1, Math.round(s.h * sc));
  // 原位置擦除用的背景色：四边外 6px 取样取众数
  const pts = [[ox + ow / 2, oy - 6], [ox + ow / 2, oy + oh + 6],
               [ox - 6, oy + oh / 2], [ox + ow + 6, oy + oh / 2]];
  const cnt = {};
  for (const [px, py] of pts) {
    if (px < 0 || py < 0 || px >= W || py >= H) continue;
    const k = sampleColor(img, Math.round(px), Math.round(py));
    if (k) cnt[k] = (cnt[k] || 0) + 1;
  }
  let bg = '255,255,255', best = 0;
  for (const k in cnt) if (cnt[k] > best) { best = cnt[k]; bg = k; }
  const g = { ctx: c.getContext('2d'), W, H, sc, bg, s,
              ox, oy, ow, oh, x: s.x, y: s.y, w: s.w, h: s.h, pic: null, erase: [ox, oy, ow, oh] };
  if (s.kind === 'picture' && s.pic_url) {
    g.pic = new Image();
    g.pic.src = s.pic_url;
  }
  // 无填充的文字对象：只擦文字实际占的那块矩形，避免擦到重叠的别的对象
  if (!s.fill && s.kind !== 'picture' && s.kind !== 'group' && s.para && s.para.length) {
    try {
      const L0 = textLayout(g, ox, oy, ow, oh);   // 注意：textLayout 要的是画布像素坐标
      const pad = 2 * sc;
      g.erase = [Math.max(ox, Math.round(L0.bx - pad)),
                 Math.max(oy, Math.round(L0.top - pad)),
                 Math.max(1, Math.min(ow, Math.round(L0.maxW + 2 * pad))),
                 Math.max(1, Math.min(oh, Math.round(L0.height + 2 * pad)))];
    } catch (e) {}
  }
  // 检查旧位置能不能安全擦掉（区域里叠着别的对象就不擦）
  try {
    g.doErase = eraseSafe(data, s, {x: g.erase[0] / sc, y: g.erase[1] / sc, w: g.erase[2] / sc, h: g.erase[3] / sc});
  } catch (e) { g.doErase = false; }
  return g;
}
function drawGhosts(list){
  if (!list || !list.length) return;
  const ctx = list[0].ctx, W = list[0].W, H = list[0].H;
  ctx.clearRect(0, 0, W, H);
  for (const g of list) {
    if (g.doErase !== false) {
      ctx.fillStyle = 'rgb(' + g.bg + ')';
      ctx.fillRect(g.erase[0], g.erase[1], g.erase[2], g.erase[3]);
    }
    const sc = g.sc;
    const x = g.x * sc, y = g.y * sc, w = g.w * sc, h = g.h * sc;
    const s = g.s || {};
    if (s.kind === 'picture') {
      if (g.pic && g.pic.complete && g.pic.naturalWidth) ctx.drawImage(g.pic, x, y, w, h);
      else { ctx.fillStyle = '#dde3ea'; ctx.fillRect(x, y, w, h); }
      continue;
    }
    if (s.oval) {
      ctx.beginPath();
      ctx.ellipse(x + w / 2, y + h / 2, Math.max(1, w / 2), Math.max(1, h / 2), 0, 0, Math.PI * 2);
      if (s.fill) { ctx.fillStyle = rgbOf(s.fill); ctx.fill(); }
      if (s.line) {
        ctx.strokeStyle = rgbOf(s.line);
        ctx.lineWidth = Math.max(1, (s.line_w || 1) * sc);
        ctx.stroke();
      }
    } else {
      if (s.fill) { ctx.fillStyle = rgbOf(s.fill); ctx.fillRect(x, y, w, h); }
      if (s.line) {
        ctx.strokeStyle = rgbOf(s.line);
        ctx.lineWidth = Math.max(1, (s.line_w || 1) * sc);
        ctx.strokeRect(x, y, w, h);
      }
    }
    if (s.para && s.para.length && s.kind !== 'group') {
      const L = textLayout(g, x, y, w, h);
      drawTextLines(g, L);
    }
  }
}
function drawGhost(g){ drawGhosts(g ? [g] : []); }

/* ---------- 拖拽（支持 Shift 多选后整体移动） ---------- */
function onHotDown(ev, slideNo, i, el, isResize){
  if (ev.button !== 0) return;
  ev.preventDefault(); ev.stopPropagation();
  if (ev.shiftKey && !isResize) {
    selectShape(slideNo, i, true);
    if (!selSet.some(e => e.slide === slideNo && e.i === i)) return;   // Shift 点掉了自己 → 不拖
  } else if (!selSet.some(e => e.slide === slideNo && e.i === i) || selSet.length === 1) {
    selectShape(slideNo, i);
  }
  const data = shapesBySlide[slideNo];
  if (!data) return;
  const s = data.shapes.find(x => x.i === i);
  if (!s) return;
  const sec = el.closest('.slide');
  const img = sec.querySelector('img');
  const rect = img.getBoundingClientRect();
  if (!rect.width) return;
  const ids = isResize ? [i] : selSet.filter(e => e.slide === slideNo).map(e => e.i);
  const group = [];
  for (const k of ids) {
    const sh = data.shapes.find(x => x.i === k);
    if (!sh) continue;
    const hel = sec.querySelector('.hotspot[data-i="' + k + '"]');
    group.push({i: k, el: hel, x: sh.x, y: sh.y, w: sh.w, h: sh.h, shape: sh});
  }
  drag = {
    slideNo, i, el, sec, isResize,
    startX: ev.clientX, startY: ev.clientY,
    ptPerPx: data.width / rect.width,
    x: s.x, y: s.y, w: s.w, h: s.h,
    moved: false, group: group, ghostByI: {}, res: null
  };
  if (ghosts[slideNo]) { clearFx(sec); delete ghosts[slideNo]; }
  try {
    for (const it of group) {
      const g = makeGhost(sec, data, it.shape);
      if (g) drag.ghostByI[it.i] = g;
    }
    const gl = Object.values(drag.ghostByI);
    if (gl.length) ghosts[slideNo] = gl;
  } catch (e) {}
  try { el.setPointerCapture(ev.pointerId); } catch (e) {}
  el.addEventListener('pointermove', onDragMove);
  el.addEventListener('pointerup', onDragUp);
  el.addEventListener('pointercancel', onDragUp);
}
function onDragMove(ev){
  if (!drag) return;
  const dx = (ev.clientX - drag.startX) * drag.ptPerPx;
  const dy = (ev.clientY - drag.startY) * drag.ptPerPx;
  if (Math.abs(ev.clientX - drag.startX) + Math.abs(ev.clientY - drag.startY) > 2) drag.moved = true;
  const data = shapesBySlide[drag.slideNo];
  drag.res = [];
  for (const it of drag.group) {
    let x = it.x, y = it.y, w = it.w, h = it.h;
    if (drag.isResize && it.i === drag.i) {
      w = Math.max(8, w + dx); h = Math.max(8, h + dy);
    } else if (!drag.isResize) {
      x = x + dx; y = y + dy;
    }
    drag.res.push({i: it.i, x: x, y: y, w: w, h: h});
    if (it.el) {
      it.el.style.left = (x / data.width * 100) + '%';
      it.el.style.top = (y / data.height * 100) + '%';
      it.el.style.width = (w / data.width * 100) + '%';
      it.el.style.height = (h / data.height * 100) + '%';
    }
    const g = drag.ghostByI[it.i];
    if (g) { g.x = x; g.y = y; g.w = w; g.h = h; }
  }
  if (Object.keys(drag.ghostByI).length) drawGhosts(Object.values(drag.ghostByI));
}
async function onDragUp(ev){
  if (!drag) return;
  const d = drag; drag = null;
  const el = d.el;
  el.removeEventListener('pointermove', onDragMove);
  el.removeEventListener('pointerup', onDragUp);
  el.removeEventListener('pointercancel', onDragUp);
  if (!d.moved) {
    if (ghosts[d.slideNo]) { clearFx(d.sec); delete ghosts[d.slideNo]; }
    return;
  }
  const data = shapesBySlide[d.slideNo];
  const items = (d.res || []).map(r => ({i: r.i, x: r2(r.x), y: r2(r.y), w: r2(r.w), h: r2(r.h)}));
  for (const r of items) {
    const s = data && data.shapes.find(x => x.i === r.i);
    if (s) { s.x = r.x; s.y = r.y; s.w = r.w; s.h = r.h; }
  }
  const payload = items.length === 1
    ? {op:'geom', slide: d.slideNo, i: items[0].i, x: items[0].x, y: items[0].y, w: items[0].w, h: items[0].h}
    : {op:'geom_many', slide: d.slideNo, items: items};
  const ok = await postEdit(payload);
  if (!ok) {
    for (const it of d.group) {
      const s = data && data.shapes.find(x => x.i === it.i);
      if (s) { s.x = it.x; s.y = it.y; s.w = it.w; s.h = it.h; }
      if (it.el && data) {
        it.el.style.left = (it.x / data.width * 100) + '%';
        it.el.style.top = (it.y / data.height * 100) + '%';
        it.el.style.width = (it.w / data.width * 100) + '%';
        it.el.style.height = (it.h / data.height * 100) + '%';
      }
    }
    if (ghosts[d.slideNo]) { clearFx(d.sec); delete ghosts[d.slideNo]; }
  }
}

/* ---------- 发编辑请求 ---------- */
async function postEdit(payload){
  try {
    const r = await fetch('/api/edit', {
      method:'POST', headers:{'Content-Type':'application/json'},
      body: JSON.stringify(payload)
    });
    const j = await r.json();
    if (!j.ok) { toast('修改失败：' + (j.error || '未知错误')); return false; }
    if (payload.op === 'undo') toast('已撤销，正在刷新…');
    else toast('已保存，正在刷新…');
    return true;
  } catch (e) {
    toast('请求失败：' + e);
    return false;
  }
}

$('applyText').onclick = async () => {
  if (!selected) return;
  const data = shapesBySlide[selected.slide];
  const s = data && data.shapes.find(x => x.i === selected.i);
  if (!s || !s.editable) return;
  const val = $('textEdit').value;
  if (val === s.text) return;
  s.text = val;
  await postEdit({op:'text', slide: selected.slide, i: selected.i, text: val});
};
async function flushPanelText(){
  // 把右侧文本框里还没「应用」的修改立刻保存（点击别处 / 切换对象 / Ctrl+S 时自动调用）
  if (!selected) return false;
  const ta = $('textEdit');
  const data = shapesBySlide[selected.slide];
  const s = data && data.shapes.find(x => x.i === selected.i);
  if (!s || !s.editable || ta.value === s.text) return false;
  const val = ta.value;
  s.text = val;
  fmtSel = null;
  await postEdit({op:'text', slide: selected.slide, i: selected.i, text: val});
  return true;
}

function doUndo(){
  if ($('undoBtn').disabled) { toast('没有可撤销的操作'); return; }
  postEdit({op:'undo'});
}
$('undoBtn').onclick = doUndo;

function flushNudge(){
  if (!window._nudgeT) return false;
  clearTimeout(window._nudgeT); window._nudgeT = null;
  const payloads = window._nudgePayloads || [];
  window._nudgePayloads = null;
  if (!payloads.length) return false;
  (async () => { for (const p of payloads) await postEdit(p); })();
  return true;
}

// Ctrl+S：网页的改动本来就是实时落盘的；这里把还没提交的（文本框里改了一半的字、待发的微调）立刻提交
async function saveNow(){
  if (await flushPanelText()) return;
  if (flushNudge()) { toast('正在保存位置…'); return; }
  const now = new Date();
  const p2 = n => String(n).padStart(2, '0');
  toast('已保存到磁盘 ' + p2(now.getHours()) + ':' + p2(now.getMinutes()) + ':' + p2(now.getSeconds()));
}

/* ---------- 快捷键 + 键盘微调 ---------- */
window.addEventListener('keydown', ev => {
  const ae = document.activeElement;
  const inInput = ae && (ae.tagName === 'TEXTAREA' || ae.tagName === 'INPUT');
  if ((ev.ctrlKey || ev.metaKey) && !ev.altKey) {
    const k = (ev.key || '').toLowerCase();
    if (k === 's') {
      ev.preventDefault();          // 拦掉浏览器的"另存网页"
      saveNow();
      return;
    }
    if (k === 'z' && !ev.shiftKey) {
      if (inInput) return;          // 输入框里保留系统自带的文字撤销
      ev.preventDefault();
      doUndo();
      return;
    }
  }
  if (inInput) return;
  if (ev.key === 'Delete') {
    if (selected) { ev.preventDefault(); deleteSelected(); }
    return;
  }
  if (!selSet.length) return;
  const map = {ArrowLeft:[-1,0], ArrowRight:[1,0], ArrowUp:[0,-1], ArrowDown:[0,1]};
  const d = map[ev.key];
  if (!d) return;
  ev.preventDefault();
  const step = ev.shiftKey ? 10 : 1;
  const bySlide = {};
  for (const e of selSet) (bySlide[e.slide] = bySlide[e.slide] || []).push(e.i);
  const payloads = [];
  for (const sl of Object.keys(bySlide)) {
    const slideNo = parseInt(sl, 10);
    const data = shapesBySlide[slideNo]; if (!data) continue;
    const sec = document.getElementById('p' + slideNo);
    const items = bySlide[sl].map(i => data.shapes.find(x => x.i === i)).filter(Boolean);
    if (!items.length) continue;
    if (sec && !ghosts[slideNo]) {
      try {
        const gl = [];
        for (const s of items) { const g = makeGhost(sec, data, s); if (g) gl.push(g); }
        if (gl.length === items.length) { ghosts[slideNo] = gl; drawGhosts(gl); }
      } catch (e) {}
    }
    for (const s of items) {
      s.x = r2(s.x + d[0] * step);
      s.y = r2(s.y + d[1] * step);
      const el = sec && sec.querySelector('.hotspot[data-i="' + s.i + '"]');
      if (el) {
        el.style.left = (s.x / data.width * 100) + '%';
        el.style.top = (s.y / data.height * 100) + '%';
      }
    }
    const gl = ghosts[slideNo];
    if (gl && gl.length === items.length) {
      gl.forEach((g, k) => { g.x = items[k].x; g.y = items[k].y; g.w = items[k].w; g.h = items[k].h; });
      drawGhosts(gl);
    }
    if (items.length === 1) {
      const s = items[0];
      payloads.push({op:'geom', slide: slideNo, i: s.i, x: s.x, y: s.y, w: s.w, h: s.h});
    } else {
      payloads.push({op:'geom_many', slide: slideNo,
                     items: items.map(s => ({i: s.i, x: s.x, y: s.y, w: s.w, h: s.h}))});
    }
  }
  if (!payloads.length) return;
  window._nudgePayloads = payloads;
  clearTimeout(window._nudgeT);
  window._nudgeT = setTimeout(async () => {
    window._nudgeT = null;
    const ps = window._nudgePayloads || [];
    window._nudgePayloads = null;
    for (const p of ps) await postEdit(p);
  }, 90);
});

/* ---------- 滚动跟踪页码 ---------- */
function updateCurSlide(){
  const stage = $('stage');
  const top = stage.getBoundingClientRect().top;
  const secs = [...stage.querySelectorAll('.slide')];
  let cur = curSlide;
  for (const sec of secs) {
    const r = sec.getBoundingClientRect();
    if (r.top - top < 160) cur = parseInt(sec.id.slice(1), 10);
  }
  const links = [...document.querySelectorAll('#nav a')];
  links.forEach(l => l.classList.toggle('cur', parseInt(l.textContent, 10) === cur));
  const pl = $('pageLabel');
  if (pl) pl.textContent = '第 ' + cur + ' 页';
  if (cur !== curSlide) { curSlide = cur; renderObjList(); }
}
$('stage').addEventListener('scroll', updateCurSlide);
$('stage').addEventListener('pointerdown', ev => {
  if (ev.target === $('stage')) clearSelection();   // 点页与页之间的空白也取消选中
});

/* ---------- 局部刷新（不重建整页） ---------- */
function applyRender(st){
  const stage = $('stage');
  const secs = [...stage.querySelectorAll('.slide')];
  if (secs.length !== st.slides) { build(st, true); return; }
  const hits = new Set(st.changed || []);
  secs.forEach((sec, k) => {
    const i = k + 1;
    const img = sec.querySelector('img');
    const hit = hits.has(i);
    if (hit) {
      // 只换被改动的页的图（没变的页内容相同，不重新下载/解码，刷新更快）
      img.src = '/slides/' + st.render_id + '/s' + pad(i) + '.png';
      img.alt = '第' + i + '页';
      sec.classList.add('changed');
      attachOverlay(sec, sec.querySelector('.ov'), i, buildSeq);
    } else if (sec.classList.contains('changed')) {
      sec.classList.remove('changed');
    }
    const tag = sec.querySelector('.pno');
    if (tag) tag.textContent = i + (hit ? ' · 已更新' : '');
    if (ghosts[i] && !(drag && drag.slideNo === i)) {
      delete ghosts[i];
      const done = () => clearFx(sec);
      if (img.decode) img.decode().then(done).catch(done); else setTimeout(done, 400);
    }
  });
  document.querySelectorAll('#nav a').forEach(a => {
    a.classList.toggle('hit', hits.has(parseInt(a.textContent, 10)));
  });
  applySelectionStyles();
}

/* ---------- 轮询 ---------- */
async function poll(){
  try {
    const r = await fetch('/api/state', {cache:'no-store'});
    const st = await r.json();
    updateChrome(st);
    if (st.ready && (st.render_id !== lastRender)) {
      const first = lastRender === null;
      lastRender = st.render_id;
      if (first) build(st, false); else applyRender(st);
      if (!first) {
        const ch = st.changed || [];
        toast(ch.length ? ('已刷新 · 改动页：第 ' + ch.join('、') + ' 页') : '已刷新');
      }
    }
  } catch (e) {
    $('dot').className = '';
    $('time').textContent = '服务器未连接';
  }
  pollTimer = setTimeout(poll, 150);
}
poll();
</script>
</body>
</html>
"""


class Handler(BaseHTTPRequestHandler):
    def log_message(self, fmt, *a):
        pass

    def _send(self, code, body, ctype):
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(body)

    def _json(self, obj, code=200):
        body = json.dumps(obj, ensure_ascii=False).encode("utf-8")
        self._send(code, body, "application/json; charset=utf-8")

    def do_GET(self):
        path = self.path.split("?", 1)[0]
        if path in ("/", "/index.html"):
            self._send(200, INDEX_HTML.encode("utf-8"), "text/html; charset=utf-8")
            return
        if path == "/api/state":
            self._json(_snapshot())
            return
        if path == "/api/shapes":
            try:
                q = self.path.split("?", 1)[1] if "?" in self.path else ""
                slide_no = 1
                for kv in q.split("&"):
                    if kv.startswith("slide="):
                        slide_no = int(kv.split("=", 1)[1])
                cur = _snapshot()["pptx"]
                if not cur or not os.path.isfile(cur):
                    self._json({"ok": False, "error": "没有 pptx"}, 404)
                    return
                data = shapes_of(cur, slide_no)
                data["ok"] = True
                self._json(data)
            except Exception as e:
                self._json({"ok": False, "error": str(e)}, 200)
            return
        if path == "/api/pic":
            try:
                q = dict(kv.split("=", 1) for kv in self.path.split("?", 1)[1].split("&") if "=" in kv)
                slide_no, idx = int(q.get("slide", 1)), int(q.get("i", 0))
                cur = _snapshot()["pptx"]
                mt = os.stat(cur).st_mtime_ns
                key = (cur, mt, slide_no, idx)
                if key not in PIC_CACHE:
                    from pptx import Presentation
                    with EDIT_LOCK:
                        prs = Presentation(cur)
                    shp = list(prs.slides)[slide_no - 1].shapes[idx]
                    blob = shp.image.blob
                    ctype = shp.image.content_type or "image/png"
                    PIC_CACHE.clear()
                    PIC_CACHE[key] = (blob, ctype)
                blob, ctype = PIC_CACHE[key]
                self._send(200, blob, ctype)
            except Exception:
                self._send(404, b"not found", "text/plain")
            return
        if path.startswith("/slides/"):
            parts = path.split("/")
            if len(parts) == 4 and parts[2].isdigit():
                fp = os.path.join(RENDERS, parts[2], os.path.basename(parts[3]))
                if os.path.isfile(fp) and fp.lower().endswith(".png"):
                    with open(fp, "rb") as f:
                        data = f.read()
                    self._send(200, data, "image/png")
                    return
            self._send(404, b"not found", "text/plain")
            return
        self._send(404, b"not found", "text/plain")

    def do_POST(self):
        path = self.path.split("?", 1)[0]
        if path not in ("/api/edit", "/api/lock"):
            self._json({"ok": False, "error": "not found"}, 404)
            return
        try:
            ln = int(self.headers.get("Content-Length") or 0)
            payload = json.loads(self.rfile.read(ln).decode("utf-8"))
            if path == "/api/lock":
                slide_no = int(payload.get("slide", 0))
                idx = int(payload.get("i", 0))
                locked = bool(payload.get("locked", True))
                cur = _snapshot()["pptx"]
                if not cur or not os.path.isfile(cur):
                    raise RuntimeError("没有 pptx")
                from pptx import Presentation
                with EDIT_LOCK:
                    prs = Presentation(cur)
                    shp = list(prs.slides)[slide_no - 1].shapes[idx]
                    name = shp.name or ""
                    try:
                        stype = str(shp.shape_type)
                    except Exception:
                        stype = ""
                    is_tbl = bool(getattr(shp, "has_table", False))
                    is_tf = bool(getattr(shp, "has_text_frame", False)) and not is_tbl
                    txt = shp.text_frame.text if is_tf else ""
                    if "GROUP" in stype:
                        kind = "group"
                    elif is_tbl:
                        kind = "table"
                    elif "PICTURE" in stype:
                        kind = "picture"
                    elif txt.strip():
                        kind = "text"
                    else:
                        kind = "shape"
                    sw_pt, sh_pt = _emu2pt(prs.slide_width), _emu2pt(prs.slide_height)
                    is_def = _is_default_locked(
                        kind, txt,
                        _emu2pt(shp.left or 0), _emu2pt(shp.top or 0),
                        _emu2pt(shp.width or 0), _emu2pt(shp.height or 0),
                        sw_pt, sh_pt)
                key = _lock_key(cur, slide_no, name)
                if locked:
                    LOCKS[key] = True
                elif is_def:
                    LOCKS[key] = False      # 默认锁定的对象被手动解锁：记成显式不锁
                else:
                    LOCKS.pop(key, None)
                _save_locks()
                self._json({"ok": True})
                return
            op = payload.get("op", "")
            do_edit(op, payload)
            self._json({"ok": True, "undo": len(UNDO)})
        except Exception as e:
            self._json({"ok": False, "error": str(e)})


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("path", nargs="?", help="要预览的 pptx 路径")
    ap.add_argument("--dir", help="自动盯这个目录下最新的 pptx")
    ap.add_argument("--port", type=int, default=8765)
    ap.add_argument("--no-open", action="store_true")
    ap.add_argument("--interval", type=float, default=0.06)
    args = ap.parse_args()

    os.makedirs(RENDERS, exist_ok=True)
    os.makedirs(UNDO_DIR, exist_ok=True)
    _load_locks()
    _cleanup_runtime()
    _clear_undo()
    for name in os.listdir(RENDERS):
        p = os.path.join(RENDERS, name)
        if os.path.isdir(p):
            for f in os.listdir(p):
                try:
                    os.remove(os.path.join(p, f))
                except OSError:
                    pass
            try:
                os.rmdir(p)
            except OSError:
                pass

    url = "http://127.0.0.1:%d/" % args.port

    class Server(ThreadingHTTPServer):
        allow_reuse_address = False   # Windows 下 True 会允许重复绑定同一端口

    try:
        srv = Server(("127.0.0.1", args.port), Handler)
    except OSError:
        print("port %d in use, open %s" % (args.port, url))
        if not args.no_open:
            try:
                os.startfile(url)
            except Exception:
                pass
        return

    t = threading.Thread(target=watcher, args=(args,), daemon=True)
    t.start()

    print("live preview:", url)
    sys.stdout.flush()
    if not args.no_open:
        try:
            os.startfile(url)
        except Exception:
            pass
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        srv.server_close()
        WORKER.close()


if __name__ == "__main__":
    main()
