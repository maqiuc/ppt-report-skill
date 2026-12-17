# -*- coding: utf-8 -*-
"""改页骨架：复制最新版 → 只重画第 PAGE 页 → 校验其他页没动 → 渲染预览。

用法：
    cd <汇报目录>
    PAGE=3 python <技能目录>/template_patch.py
    SRC=xxx_v12.pptx PAGE=9 DST=xxx_v13.pptx python <技能目录>/template_patch.py

把它复制成 xxx_patch.py 再往里填内容，别直接改本文件。
"""
import os
import re
import shutil
import subprocess
import sys
from pptx import Presentation

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import ppt_kit as K                                    # noqa: E402

FOLDER = os.path.dirname(HERE)                         # <汇报目录>
PAGE = int(os.environ.get("PAGE", "3")) - 1            # 1 基 → 0 基


def newest_pptx():
    cand = [os.path.join(FOLDER, f) for f in os.listdir(FOLDER)
            if f.endswith(".pptx") and not f.startswith("~$")]
    return max(cand, key=os.path.getmtime)


def next_version(path):
    m = re.search(r"_v(\d+)\.pptx$", path)
    if not m:
        return path[:-5] + "_v2.pptx"
    return path[:m.start(1)] + str(int(m.group(1)) + 1) + ".pptx"


SRC = os.environ.get("SRC") or newest_pptx()
DST = os.environ.get("DST") or next_version(SRC)
shutil.copyfile(SRC, DST)

prs = Presentation(DST)
old_texts = [[sh.text_frame.text for sh in s.shapes if sh.has_text_frame]
             for s in prs.slides]

# ---------------------------------------------------------------- 改这一页
s = prs.slides[PAGE]
K.clear_slide(s)
K.header(s, "页标题写这里")            # 需要四段进度条时换 K.header_step(s, 标题, 步骤号)

# TODO: 在这里画内容。常用件：
#   K.picture(s, 图, x, y, w=宽)               ← 高度按比例自动
#   K.label_box(s, x, y, w, 26, "小标题")       ← 12 pt 深蓝标签
#   K.bullets(s, x, y, w, h, [...], size=10.5)  ← 支持 **加粗** / _{下标} / ^{上标}
#   K.table(s, x, y, w, [列宽...], [[...]], row_h=26, font_size=9.5)
#   K.stat_tile(s, x, y, w, h, "514 m", "仿真值")
#   K.caption(s, x, y, w, "图 15  ……")
# 安全区：x 40→932，y 74→496

prs.save(DST)

# ---------------------------------------------------------------- 校验
new = Presentation(DST)
assert len(new.slides) == len(old_texts), "页数变了"
bad = [i + 1 for i in range(len(old_texts)) if i != PAGE
       and [sh.text_frame.text for sh in new.slides[i].shapes if sh.has_text_frame] != old_texts[i]]
assert not bad, "这些页被改动了：%s" % bad
print("saved:", DST)
print("其他 %d 页逐文本一致" % (len(old_texts) - 1))

# ---------------------------------------------------------------- 预览
subprocess.run([sys.executable, os.path.join(HERE, "preview_ppt.py")],
               env=dict(os.environ, SRC=DST), check=True)
