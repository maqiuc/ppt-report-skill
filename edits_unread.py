# -*- coding: utf-8 -*-
"""查看用户在网页里改了什么（带游标，按 pptx 文件分别记）：只列上次确认之后的新改动。

用法（python）：
  python edits_unread.py                       # 列出所有文件的未读改动
  python edits_unread.py --file deck.pptx      # 只看某个 pptx 的未读改动
  python edits_unread.py --ack                 # 确认已读（所有文件）
  python edits_unread.py --ack --file deck.pptx# 只确认这个文件（别的文件的未读不受影响）
  python edits_unread.py --all                 # 忽略游标，打印全部历史

日志每行是 JSON，带 "file"（pptx 文件名）。游标在 _live/edits_cursor.json：
  {"files": {"deck.pptx": 末次确认时的日志总行数}}
单实例单 deck 时直接用 --ack 即可；换过 deck 也不会互相吞掉未读。
"""
import argparse
import json
import os

HERE = os.path.dirname(os.path.abspath(__file__))
RUNTIME = os.path.join(HERE, "_live")
LOG = os.path.join(RUNTIME, "edits.jsonl")
CUR = os.path.join(RUNTIME, "edits_cursor.json")


def _load_cur():
    try:
        with open(CUR, encoding="utf-8") as f:
            d = json.load(f)
        if isinstance(d, dict) and isinstance(d.get("files"), dict):
            return d["files"]
    except Exception:
        pass
    return {}


def _save_cur(files):
    os.makedirs(RUNTIME, exist_ok=True)
    with open(CUR, "w", encoding="utf-8") as f:
        json.dump({"files": files}, f, ensure_ascii=False, indent=1)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--file", default="", help="只看/只确认这个 pptx 文件（文件名）")
    ap.add_argument("--ack", action="store_true", help="确认已读，把游标推进到末尾")
    ap.add_argument("--all", action="store_true", help="忽略游标，打印全部")
    args = ap.parse_args()
    if not os.path.isfile(LOG):
        print("(还没有 edits.jsonl)")
        return
    with open(LOG, encoding="utf-8", errors="replace") as f:
        lines = f.read().splitlines()
    cur = _load_cur()

    # 给老日志（没 file 字段的行）归到 ""，从当前未读里也展示
    parsed = []
    for idx, line in enumerate(lines):
        try:
            rec = json.loads(line)
            fname = rec.get("file", "")
        except Exception:
            rec, fname = {"raw": line}, ""
        parsed.append((idx, fname, line))

    if args.file:
        targets = [args.file]
    else:
        targets = sorted(set(f for _, f, _ in parsed if f))

    total_new = 0
    for fname in targets:
        start = 0 if args.all else int(cur.get(fname, 0))
        out = [(idx, line) for idx, f, line in parsed if f == fname and idx >= start]
        if args.all:
            # 老日志没有 file 的，也归到 --all 输出
            pass
        if out:
            print("== %s  (%d 条未读)" % (fname or "(未知文件)", len(out)))
            for _, line in out:
                print(line)
            total_new += len(out)
    if not args.all and not args.file:
        others = [(idx, line) for idx, f, line in parsed if not f and idx >= int(cur.get("", 0))]
        if others:
            print("== (老日志无文件名字段) (%d 条)" % len(others))
            for _, line in others:
                print(line)
            total_new += len(others)
    if total_new == 0:
        print("(没有未读改动)")

    if args.ack:
        end = len(lines)
        if args.file:
            cur[args.file] = end
            print("已确认 %s，游标 -> %d" % (args.file, end))
        else:
            for fname in targets + ([ "" ] if any(not f for _, f, _ in parsed) else []):
                cur[fname] = end
            print("已确认全部，游标 ->", end)
        _save_cur(cur)


if __name__ == "__main__":
    main()
