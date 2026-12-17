# -*- coding: utf-8 -*-
"""实时预览编辑器的冒烟测试（起一个临时服务器、在临时副本上把所有操作跑一遍）。

用法：python smoke_test.py
不碰你的真实 pptx；全部在临时目录的副本 + 端口 8799 上做，结束自动清理。
"""
import json
import os
import shutil
import subprocess
import sys
import tempfile
import time
import urllib.request

HERE = os.path.dirname(os.path.abspath(__file__))
SAMPLE = os.environ.get("PPT_SMOKE_PPTX", "")
PORT = 8799
BASE = "http://127.0.0.1:%d" % PORT

def make_sample(path):
    """造一个 4 页的小样本（标题 / 正文 / 色块），不依赖任何外部文件。"""
    from pptx import Presentation
    from pptx.util import Pt
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    prs = Presentation()
    prs.slide_width = Pt(960)
    prs.slide_height = Pt(540)
    for n in range(4):
        s = prs.slides.add_slide(prs.slide_layouts[6])
        tb = s.shapes.add_textbox(Pt(60), Pt(40), Pt(700), Pt(60))
        tb.text_frame.text = "第 %d 页 测试标题" % (n + 1)
        r = tb.text_frame.paragraphs[0].runs[0]
        r.font.size = Pt(28)
        r.font.bold = True
        body = s.shapes.add_textbox(Pt(60), Pt(130), Pt(600), Pt(120))
        body.text_frame.text = "第一行文字\n第二行文字"
        for p in body.text_frame.paragraphs:
            for rr in p.runs:
                rr.font.size = Pt(16)
        bar = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Pt(60), Pt(320), Pt(160), Pt(10))
        bar.fill.solid()
        bar.fill.fore_color.rgb = RGBColor(0x25, 0x63, 0xA8)
        bar.line.fill.background()
    prs.save(path)


PASS, FAIL = [], []


def check(name, cond, detail=""):
    (PASS if cond else FAIL).append(name)
    print(("  PASS " if cond else "  FAIL ") + name + (("  -- " + str(detail)) if (detail and not cond) else ""))


def get(path):
    return json.loads(urllib.request.urlopen(BASE + path, timeout=20).read().decode("utf-8"))


def post(path, obj):
    req = urllib.request.Request(BASE + path, data=json.dumps(obj).encode("utf-8"),
                                 headers={"Content-Type": "application/json"})
    return json.loads(urllib.request.urlopen(req, timeout=30).read().decode("utf-8"))


def edit(payload):
    return post("/api/edit", payload)


def wait_render(after_rid, timeout=15):
    t0 = time.time()
    while time.time() - t0 < timeout:
        st = get("/api/state")
        if st.get("ready") and st.get("render_id", 0) > after_rid and not st.get("rendering"):
            return st
        time.sleep(0.1)
    return get("/api/state")


def shapes(sl):
    return get("/api/shapes?slide=%d" % sl)["shapes"]


def _ppt_pids():
    try:
        out = subprocess.run(["powershell", "-NoProfile", "-Command",
                              "Get-Process POWERPNT -ErrorAction SilentlyContinue | ForEach-Object { $_.Id }"],
                             capture_output=True, text=True, timeout=15).stdout
        return set(int(x) for x in out.split() if x.strip().isdigit())
    except Exception:
        return set()


def unit_checks(tmp):
    """表格增删行列/格式、取消组合、换图保比例、新页复制模板元素（直接用 live_preview 函数）。"""
    import base64
    import io
    sys.path.insert(0, HERE)
    import live_preview as L
    from pptx import Presentation
    from pptx.util import Pt
    from PIL import Image
    p = os.path.join(tmp, "unit.pptx")
    prs = Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bio = io.BytesIO()
    Image.new("RGB", (80, 45), (240, 240, 240)).save(bio, "PNG")
    bio.seek(0)
    s.shapes.add_picture(bio, 0, 0, prs.slide_width, prs.slide_height)
    mt = s.shapes.add_textbox(Pt(884), Pt(507), Pt(45), Pt(15))
    mt.text_frame.text = "忠信笃敬"
    tbl = s.shapes.add_table(2, 2, Pt(40), Pt(40), Pt(300), Pt(100)).table
    for rr in range(2):
        for cc in range(2):
            tbl.cell(rr, cc).text_frame.text = "%d%d" % (rr, cc)
    grp = s.shapes.add_group_shape()
    tb = grp.shapes.add_textbox(Pt(100), Pt(100), Pt(150), Pt(30))
    tb.text_frame.text = "组内"
    prs.save(p)

    prs = Presentation(p)
    idx_tbl = [k for k, sh in enumerate(prs.slides[0].shapes) if getattr(sh, "has_table", False)][0]
    L._table_add_row(prs, 1, idx_tbl)
    L._table_add_col(prs, 1, idx_tbl)
    t = list(prs.slides[0].shapes)[idx_tbl].table
    check("unit: table add row/col", len(t.rows) == 3 and len(t.columns) == 3, (len(t.rows), len(t.columns)))
    L._table_format(prs, 1, idx_tbl, 0, 0, {"size": 20, "bold": True})
    r0 = t.cell(0, 0).text_frame.paragraphs[0].runs[0]
    check("unit: table cell format", r0.font.size.pt == 20 and r0.font.bold is True)
    L._table_del_row(prs, 1, idx_tbl)
    L._table_del_col(prs, 1, idx_tbl)
    t = list(prs.slides[0].shapes)[idx_tbl].table
    check("unit: table del row/col", len(t.rows) == 2 and len(t.columns) == 2, (len(t.rows), len(t.columns)))
    gi = [k for k, sh in enumerate(prs.slides[0].shapes) if hasattr(sh, "shapes")][0]
    L._apply_ungroup(prs, 1, gi)
    txts = [sh.text_frame.text for sh in prs.slides[0].shapes if getattr(sh, "has_text_frame", False)]
    check("unit: ungroup surfaces child textbox", "组内" in txts, txts)
    L._apply_page_add(prs)
    newp = prs.slides[-1]
    new_txt = [sh.text_frame.text for sh in newp.shapes if getattr(sh, "has_text_frame", False)]
    new_pics = [sh for sh in newp.shapes if "PICTURE" in str(sh.shape_type)]
    check("unit: page_add copies bg+校训", ("忠信笃敬" in new_txt) and len(new_pics) >= 1, new_txt)

    prs2 = Presentation()
    s2 = prs2.slides.add_slide(prs2.slide_layouts[6])
    b2 = io.BytesIO()
    Image.new("RGB", (10, 10), (9, 9, 9)).save(b2, "PNG")
    b2.seek(0)
    s2.shapes.add_picture(b2, Pt(50), Pt(50), Pt(200), Pt(100))
    b3 = io.BytesIO()
    Image.new("RGB", (100, 100), (200, 0, 0)).save(b3, "PNG")
    L._apply_replace_image(prs2, 1, 0, base64.b64encode(b3.getvalue()).decode())
    sh = prs2.slides[0].shapes[0]
    check("unit: replace_image keeps aspect",
          abs(L._emu2pt(sh.width) - 100) < 0.6 and abs(L._emu2pt(sh.height) - 100) < 0.6,
          (L._emu2pt(sh.width), L._emu2pt(sh.height)))


def main():
    pids_before = _ppt_pids()
    tmp = tempfile.mkdtemp(prefix="ppt_smoke_")
    deck = os.path.join(tmp, "smoke.pptx")
    if SAMPLE and os.path.isfile(SAMPLE):
        shutil.copyfile(SAMPLE, deck)
    else:
        make_sample(deck)
    srv = None
    rt = os.path.join(tmp, "_live")
    env = dict(os.environ)
    env["PPT_LIVE_RUNTIME"] = rt
    try:
        srv = subprocess.Popen([sys.executable, "live_preview.py", deck, "--no-open", "--port", str(PORT)],
                               cwd=HERE, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                               creationflags=subprocess.CREATE_NO_WINDOW, env=env)
        st = None
        for _ in range(150):
            time.sleep(0.1)
            try:
                st = get("/api/state")
                if st.get("ready"):
                    break
            except Exception:
                pass
        check("server boot & first render", bool(st and st.get("ready")), st)
        check("slides == 4", st and st.get("slides") == 4, st)

        html = urllib.request.urlopen(BASE + "/", timeout=10).read().decode("utf-8")
        for key in ("delShape", "lockShape", "copyShape", "addText", "addRect", "replaceImg",
                    "alignRow", "pageAdd", "tblBox", "grpBox", "inline-edit", "drawGhosts"):
            check("page has " + key, key in html)

        s1 = shapes(1)
        check("shapes list non-empty", len(s1) > 0, len(s1))

        # --- 文本 / 格式 ---
        rid = get("/api/state")["render_id"]
        tgt = [s for s in s1 if s["editable"] and s["text"].strip()][0]
        r = edit({"op": "text", "slide": 1, "i": tgt["i"], "text": tgt["text"] + "X"})
        check("text edit ok", r.get("ok"), r)
        st = wait_render(rid)
        check("text edit rendered", st["render_id"] > rid)
        s1 = shapes(1)
        check("text edit persisted", any(s["i"] == tgt["i"] and s["text"].endswith("X") for s in s1))

        rid = st["render_id"]
        r = edit({"op": "format", "slide": 1, "i": tgt["i"], "fields": {"size": 22, "bold": True, "color": [200, 0, 0]},
                  "start": 0, "end": 2})
        check("format range ok", r.get("ok"), r)
        st = wait_render(rid)
        s1 = shapes(1)
        s = [x for x in s1 if x["i"] == tgt["i"]][0]
        runs = [rr for p in (s.get("para") or []) for rr in p.get("runs", [])]
        check("format applied to part", any(rr["size"] == 22 and rr["bold"] for rr in runs), runs[:4])

        # --- 移动 / 批量移动 ---
        rid = st["render_id"]
        s = [x for x in s1 if x["editable"]][0]
        r = edit({"op": "geom_many", "slide": 1, "items": [{"i": s["i"], "x": s["x"] + 5, "y": s["y"], "w": s["w"], "h": s["h"]}]})
        check("geom_many ok", r.get("ok"), r)
        wait_render(rid)
        s2 = [x for x in shapes(1) if x["i"] == s["i"]][0]
        check("geom_many persisted", abs(s2["x"] - (s["x"] + 5)) < 0.01, s2)

        # --- zorder / copy / add / delete ---
        rid = get("/api/state")["render_id"]
        check("zorder top ok", edit({"op": "zorder", "slide": 1, "i": s["i"], "dir": "top"}).get("ok"))
        st = wait_render(rid)
        rid = st["render_id"]
        n_before = len(shapes(1))
        check("copy ok", edit({"op": "copy", "slide": 1, "i": 0}).get("ok"))
        st = wait_render(rid)
        rid = st["render_id"]
        check("copy added shape", len(shapes(1)) == n_before + 1, (n_before, len(shapes(1))))

        n_before = len(shapes(1))
        check("add_text ok", edit({"op": "add_text", "slide": 1, "x": 300, "y": 200, "w": 220, "h": 40, "text": "冒烟"}).get("ok"))
        st = wait_render(rid)
        rid = st["render_id"]
        s1 = shapes(1)
        check("add_text visible", len(s1) == n_before + 1 and any("冒烟" in (x["text"] or "") for x in s1))
        check("add_rect ok", edit({"op": "add_rect", "slide": 1, "x": 300, "y": 300, "w": 120, "h": 60}).get("ok"))
        st = wait_render(rid)
        rid = st["render_id"]
        s1 = shapes(1)
        check("add_rect visible", len(s1) == n_before + 2)

        new_i = [x["i"] for x in s1 if "冒烟" in (x["text"] or "")][0]
        check("delete_many ok", edit({"op": "delete_many", "slide": 1, "indices": [new_i]}).get("ok"))
        st = wait_render(rid)
        rid = st["render_id"]
        check("delete persisted", all("冒烟" not in (x["text"] or "") for x in shapes(1)))

        # --- 锁定 ---
        r = post("/api/lock", {"slide": 1, "i": 0, "locked": True})
        check("lock ok", r.get("ok"), r)
        check("lock state served", shapes(1)[0]["locked"] is True)
        post("/api/lock", {"slide": 1, "i": 0, "locked": False})

        # --- 页面操作 ---
        n_sl = get("/api/state")["slides"]
        rid = get("/api/state")["render_id"]
        check("page_add ok", edit({"op": "page_add", "slide": 1}).get("ok"))
        st = wait_render(rid)
        check("page_add -> %d slides" % (n_sl + 1), st["slides"] == n_sl + 1, st["slides"])
        rid = st["render_id"]
        check("page_move ok", edit({"op": "page_move", "slide": st["slides"], "dir": "up"}).get("ok"))
        st = wait_render(rid)
        check("page_move rendered", st["render_id"] > rid)
        rid = st["render_id"]
        check("page_delete ok", edit({"op": "page_delete", "slide": st["slides"]}).get("ok"))
        st = wait_render(rid)
        check("page_delete -> %d slides" % n_sl, st["slides"] == n_sl, st["slides"])

        # --- undo ---
        u = edit({"op": "undo"})
        check("undo ok", u.get("ok"), u)

        # --- 编辑日志 & 版本备份 ---
        logp = os.path.join(rt, "edits.jsonl")
        check("edits.jsonl written", os.path.isfile(logp) and os.path.getsize(logp) > 0)
        vd = os.path.join(rt, "versions")
        check("version snapshots created", os.path.isdir(vd) and any(os.listdir(os.path.join(vd, d)) for d in os.listdir(vd) if os.path.isdir(os.path.join(vd, d))))

        # --- 浏览器 DOM 冒烟（headless Edge 真跑一遍前端 JS） ---
        edge = r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"
        if os.path.isfile(edge):
            try:
                r = subprocess.run([edge, "--headless=new", "--disable-gpu",
                                    "--virtual-time-budget=6000", "--dump-dom", BASE + "/"],
                                   capture_output=True, text=True, timeout=90,
                                   encoding="utf-8", errors="replace")
                dom = r.stdout or ""
                check("browser DOM: slides rendered", dom.count('class="slide') >= 4, dom.count('class="slide'))
                check("browser DOM: object list populated", ('class="obj' in dom) and ('class="lk"' in dom))
                check("browser DOM: nav links", dom.count('href="#p') >= 4, dom.count('href="#p'))
                check("browser DOM: ghost/table/group hooks present",
                      all(k in dom for k in ("drawGhosts", "renderTableBox", "renderGroupBox")))
            except Exception as e:
                check("browser DOM test ran", False, str(e))
        else:
            print("  (skip browser DOM test: Edge not found)")

        # --- 表格 / 组合 / 图片 / 新页模板 单元测试（不经过服务器） ---
        unit_checks(tmp)
    finally:
        if srv is not None:
            try:
                srv.kill()
            except Exception:
                pass
        time.sleep(0.8)
        # 只杀本测试新拉起来的 PowerPoint 进程，别动别的预览服务
        for pid in (_ppt_pids() - pids_before):
            subprocess.run(["taskkill", "/F", "/PID", str(pid)], capture_output=True)
        time.sleep(0.3)
        shutil.rmtree(tmp, ignore_errors=True)

    print("\n==== %d passed, %d failed ====" % (len(PASS), len(FAIL)))
    if FAIL:
        print("FAILED:", ", ".join(FAIL))
        sys.exit(1)


if __name__ == "__main__":
    main()
