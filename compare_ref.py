# -*- coding: utf-8 -*-
"""样张 vs 成稿 并排对比图生成器（反偷懒自查用）。

用法（python）：
  python compare_ref.py <pptx> --ref "<样张目录或通配符>" [--pairs "1=1,2=3"] [--out <输出目录>] [--width 1000]

- --ref  样张图片所在目录（目录下所有 png/jpg），或直接给通配符如 "_preview\\tpl_p*.png"
- --pairs  左边=pptx 页码，右边=样张序号（1 起，按文件名排序）；不给则第 i 页对第 i 张
- 成稿页用 PowerPoint COM 真渲染（同 live_preview），左边样张、右边成稿拼成一张图
- 输出：<out>\\cmp_p01_vs_S01.png ... 和 index.html（浏览器一次看完所有对比）
"""
import argparse
import glob
import os
import shutil
import sys
import tempfile

from PIL import Image, ImageDraw, ImageFont

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import live_preview as L

BG = (20, 22, 26)
BAR = (32, 37, 45)
FG = (230, 232, 236)
DIM = (139, 147, 161)


def _font(size):
    for p in (r"C:\Windows\Fonts\msyh.ttc", r"C:\Windows\Fonts\msyhbd.ttc", r"C:\Windows\Fonts\simhei.ttf"):
        try:
            return ImageFont.truetype(p, size)
        except Exception:
            pass
    return ImageFont.load_default()


def _ref_list(ref):
    if os.path.isdir(ref):
        files = []
        for ext in ("*.png", "*.jpg", "*.jpeg", "*.PNG", "*.JPG"):
            files.extend(glob.glob(os.path.join(ref, ext)))
    else:
        files = glob.glob(ref)
    files = sorted(set(f for f in files if os.path.isfile(f)))
    return files


def _tile(img, width, label, sub, font, font_s):
    im = img.convert("RGB")
    scale = width / im.width
    nh = max(1, int(round(im.height * scale)))
    im = im.resize((width, nh), Image.LANCZOS)
    bar_h = 46
    tile = Image.new("RGB", (width, bar_h + nh), BAR)
    d = ImageDraw.Draw(tile)
    d.text((14, 9), label, fill=FG, font=font)
    d.text((width - 14 - int(d.textlength(sub, font=font_s)), 14), sub, fill=DIM, font=font_s)
    tile.paste(im, (0, bar_h))
    return tile


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pptx")
    ap.add_argument("--ref", default="", help="样张目录 或 通配符；不给默认用 <pptx所在目录>\\_work\\ref")
    ap.add_argument("--pairs", default="", help='如 "1=1,2=3"（成稿页=样张序号）')
    ap.add_argument("--out", default="", help="输出目录（默认 <pptx所在目录>\\_work\\cmp）")
    ap.add_argument("--width", type=int, default=1000, help="每边宽度 px")
    args = ap.parse_args()

    pptx = os.path.abspath(args.pptx)
    if not os.path.isfile(pptx):
        raise SystemExit("找不到 pptx: %s" % pptx)
    ref = args.ref or os.path.join(os.path.dirname(pptx), "_work", "ref")
    refs = _ref_list(ref)
    if not refs:
        raise SystemExit("没找到样张图片: %s（总线下把这个项目的样张放在 <项目>\\_work\\ref\\）" % ref)

    pairs = []
    if args.pairs.strip():
        for part in args.pairs.split(","):
            if "=" in part:
                a, b = part.split("=", 1)
                pairs.append((int(a.strip()), int(b.strip())))
    else:
        n = min(len(refs), 9999)
        pairs = [(i + 1, i + 1) for i in range(n)]

    out_dir = os.path.abspath(args.out) if args.out else os.path.join(os.path.dirname(pptx), "_work", "cmp")
    os.makedirs(out_dir, exist_ok=True)

    slides_needed = sorted({p for p, _ in pairs})
    tmp = tempfile.mkdtemp(prefix="cmp_render_")
    try:
        try:
            L.export_pptx(pptx, tmp, slides=slides_needed)
        except Exception as e:
            raise SystemExit("渲染成稿失败: %s" % e)

        font = _font(22)
        font_s = _font(15)
        made = []
        pad, gap = 18, 16
        for sn, rn in pairs:
            if rn < 1 or rn > len(refs):
                print("跳过 %d=%d：样张序号超出（共 %d 张）" % (sn, rn, len(refs)))
                continue
            ren = os.path.join(tmp, "s%02d.png" % sn)
            if not os.path.isfile(ren):
                print("跳过 %d=%d：成稿没有第 %d 页" % (sn, rn, sn))
                continue
            ref_path = refs[rn - 1]
            left = _tile(Image.open(ref_path), args.width, "样张 %s" % os.path.basename(ref_path), "", font, font_s)
            right = _tile(Image.open(ren), args.width, "成稿 第 %d 页" % sn, os.path.basename(pptx), font, font_s)
            H = max(left.height, right.height)
            canvas = Image.new("RGB", (pad + args.width + gap + args.width + pad, H + 2 * pad), BG)
            canvas.paste(left, (pad, pad))
            canvas.paste(right, (pad + args.width + gap, pad))
            outp = os.path.join(out_dir, "cmp_p%02d_vs_S%02d.png" % (sn, rn))
            canvas.save(outp)
            made.append((outp, sn, rn, ref_path))

        if not made:
            raise SystemExit("没有生成任何对比图")

        html = ["<!doctype html><meta charset='utf-8'><title>样张 vs 成稿</title>",
                "<body style='background:#14161a;color:#e6e8ec;font-family:Microsoft YaHei;margin:24px'>",
                "<h2>%s</h2>" % os.path.basename(pptx)]
        for outp, sn, rn, ref_path in made:
            html.append("<div style='margin:18px 0'><div style='color:#8b93a1;margin-bottom:6px'>"
                        "第 %d 页 &nbsp;vs&nbsp; 样张 %s</div>"
                        "<img src='%s' style='max-width:100%%;border-radius:6px'></div>"
                        % (sn, os.path.basename(ref_path), os.path.basename(outp)))
        html.append("</body>")
        idx = os.path.join(out_dir, "index.html")
        with open(idx, "w", encoding="utf-8") as f:
            f.write("\n".join(html))
        print("对比图 %d 张 -> %s" % (len(made), out_dir))
        print("总览页: %s" % idx)
        for outp, sn, rn, _ in made:
            print("  ", os.path.basename(outp))
    finally:
        try:
            L.WORKER.close()
        except Exception:
            pass
        shutil.rmtree(tmp, ignore_errors=True)


if __name__ == "__main__":
    main()
