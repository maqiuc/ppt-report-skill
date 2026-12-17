# -*- coding: utf-8 -*-
"""改版逐页文本比对：证实"没点名的页一字不差"。

用法（python）：
  python patch_verify.py <改前.pptx> <改后.pptx> [--expect "4,7"]

- 逐页抽取文字（段落/run 文本按顺序拼起来，表格单元格也算）比较改前改后；
- --expect：允许改动的页（逗号分隔，1 起）；不给则只报告；
- 若 --expect 之外的页有任何文字差异 → 退出码 2（未动页被动过，必须修）。
退出码：0 通过 / 2 未点名的页有改动 / 1 用法或读取错误。
"""
import argparse
import os
import sys


def _shape_texts(shp, out):
    try:
        if getattr(shp, "has_table", False):
            for r in shp.table.rows:
                for c in r.cells:
                    out.append(c.text_frame.text)
            return
        if hasattr(shp, "shapes") and not getattr(shp, "has_text_frame", False):
            for ch in shp.shapes:
                _shape_texts(ch, out)
            return
        if getattr(shp, "has_text_frame", False):
            for p in shp.text_frame.paragraphs:
                t = "".join(r.text for r in p.runs)
                if p.text and not t:
                    t = p.text
                out.append(t)
    except Exception:
        pass


def slide_texts(path):
    from pptx import Presentation
    prs = Presentation(path)
    pages = []
    for s in prs.slides:
        out = []
        for shp in s.shapes:
            _shape_texts(shp, out)
        pages.append("\n".join(out))
    return pages


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("before")
    ap.add_argument("after")
    ap.add_argument("--expect", default="", help='允许改动的页码，如 "4,7"')
    args = ap.parse_args()
    for p in (args.before, args.after):
        if not os.path.isfile(p):
            print("找不到文件:", p)
            sys.exit(1)
    try:
        a = slide_texts(args.before)
        b = slide_texts(args.after)
    except Exception as e:
        print("读取 pptx 失败:", e)
        sys.exit(1)

    expect = set()
    if args.expect.strip():
        expect = set(int(x) for x in args.expect.replace("，", ",").split(",") if x.strip())

    print("改前 %d 页 / 改后 %d 页" % (len(a), len(b)))
    if len(a) != len(b):
        print("!! 页数不一致")
    changed, same = [], []
    for i in range(max(len(a), len(b))):
        ta = a[i] if i < len(a) else "<缺页>"
        tb = b[i] if i < len(b) else "<缺页>"
        if ta == tb:
            same.append(i + 1)
        else:
            changed.append(i + 1)

    bad = [p for p in changed if expect and p not in expect]
    print("文字未变的页:", same if same else "（无）")
    print("文字有变的页:", changed if changed else "（无）")
    for p in changed:
        if p > len(a) or p > len(b):
            print("  p%d: 页被增删" % p)
            continue
        old = (a[p - 1] or "").splitlines()
        new = (b[p - 1] or "").splitlines()
        print("  p%d: %d 行 -> %d 行" % (p, len(old), len(new)))
        if p in expect:
            print("      （--expect 允许改动）")
        else:
            for line in old:
                if line not in new:
                    print("      - " + line[:80])
            for line in new:
                if line not in old:
                    print("      + " + line[:80])

    if bad:
        print("!! 这些未点名的页被动了（禁止）: %s" % bad)
        sys.exit(2)
    if expect and not (set(changed) <= expect):
        sys.exit(2)
    print("OK：未点名的页逐字一致" if expect else "OK（未指定 --expect，仅报告）")


if __name__ == "__main__":
    main()
