# -*- coding: utf-8 -*-
"""长期版本备份：查看 / 恢复。

每次网页保存、以及 AI（外部）改过 pptx 后，live_preview 都会把当时的文件存一份到
_live/versions/<文件名>\\<时间戳>_<来源>.pptx（每个文件留最近 30 份）。

用法（python）：
  python versions.py list <pptx路径>
  python versions.py restore <pptx路径> <备份文件名>     # 或者 --last
"""
import argparse
import os
import shutil
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
VERSIONS_DIR = os.path.join(HERE, "_live", "versions")


def _vdir(pptx):
    stem = os.path.splitext(os.path.basename(os.path.abspath(pptx)))[0]
    return os.path.join(VERSIONS_DIR, stem)


def main():
    ap = argparse.ArgumentParser()
    sub = ap.add_subparsers(dest="cmd")
    p1 = sub.add_parser("list")
    p1.add_argument("pptx")
    p2 = sub.add_parser("restore")
    p2.add_argument("pptx")
    p2.add_argument("name", nargs="?", default="")
    p2.add_argument("--last", action="store_true")
    args = ap.parse_args()
    if not args.cmd or not getattr(args, "pptx", None):
        ap.print_help()
        return

    pptx = os.path.abspath(args.pptx)
    d = _vdir(pptx)
    files = sorted(f for f in os.listdir(d) if f.endswith(".pptx")) if os.path.isdir(d) else []
    if args.cmd == "list":
        if not files:
            print("(没有备份:", d, ")")
            return
        for f in files:
            p = os.path.join(d, f)
            print("%s  %8d bytes  %s" % (f, os.path.getsize(p), time.strftime("%m-%d %H:%M:%S", time.localtime(os.path.getmtime(p)))))
        return

    # restore
    if not files:
        raise SystemExit("没有备份可恢复")
    name = files[-1] if (args.last or not args.name) else args.name
    if name not in files:
        raise SystemExit("找不到备份: %s\n可用:\n  %s" % (name, "\n  ".join(files)))
    src = os.path.join(d, name)
    os.makedirs(d, exist_ok=True)
    cur_bk = os.path.join(d, time.strftime("%Y%m%d_%H%M%S") + "_before_restore.pptx")
    if os.path.isfile(pptx):
        shutil.copyfile(pptx, cur_bk)
    tmp = os.path.join(d, "_restore_tmp.pptx")
    shutil.copyfile(src, tmp)
    try:
        os.replace(tmp, pptx)
    except PermissionError:
        os.remove(tmp)
        raise SystemExit("恢复失败：文件被占用（PowerPoint 里开着？先关掉）")
    print("已恢复:", name, "->", pptx)
    print("恢复前的状态另存为:", os.path.basename(cur_bk))


if __name__ == "__main__":
    main()
