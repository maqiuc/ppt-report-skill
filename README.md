# ppt-report-skill

一个给 **Claude Code** 用的 PPT 制作 / 修改技能：把「做汇报 PPT 的固定流程」写成了 `SKILL.md`，并附带一套本机工具——
其中核心是 **实时预览 + 网页直接编辑**：改一行字/拖一下位置，约 0.3 秒后浏览器里的真渲染页面自动刷新。

> 适用环境：**Windows** + 本机已安装 **Microsoft PowerPoint**（用于无界面导出真渲染 PNG）+ Python 3（`python-pptx`、`Pillow`）。

---

## 功能一览

### 1. 网页编辑器（`live_preview.py`）
盯住一个 `.pptx`，一保存就用 PowerPoint COM 导出每页 1920×1080 PNG，浏览器页面 `http://127.0.0.1:8765/` 自动刷新并标出改动页；**并且可以直接在网页里改**：

- 点选对象；**Shift+点击多选**（可跨页）：整体拖动、方向键整体微调、对齐（左 / 横中 / 右 / 顶 / 纵中 / 底）
- 改文字：右侧文本框（点别处自动保存）或**双击对象就地编辑**（Esc 取消）
- 改格式：字号 `−/＋`、加粗、斜体、颜色、字体、对齐；在文本框里选中部分文字 → **只改选中部分**（富文本，后端自动拆 run）
- 拖动 / 拖右下角缩放 / 方向键微调（Shift ×10），拖动有 canvas「幽灵图层」零延迟预览
- 层级（置顶 / 上移 / 下移 / 置底）、复制对象、＋文本框、＋矩形、替换图片（保持比例居中放进原框）
- 表格：单元格文字、单元格格式、＋行 / －行 / ＋列 / －列
- 组合：逐个改子对象文字、**取消组合**
- 页面操作：＋新页（自动复制第 1 页的背景/校徽/校训等默认锁定模板元素）、上移、下移、删本页
- 锁定：背景整图、左上角校徽校名、校训默认锁定，不能误选；对象列表左侧 🔒 可锁定/解锁
- 删除（按钮或 Delete 键）；点页面空白处取消选中
- `Ctrl+Z` 撤销（30 步，按页只重渲改动页）、`Ctrl+S` 保存
- 每次改动约 0.25 秒出图，点别处自动保存；每次保存都有长期快照

### 2. 配套脚本
| 文件 | 作用 |
|---|---|
| `live_preview.py` | 实时预览 + 网页编辑器（本地 HTTP 服务，端口 8765） |
| `实时预览.bat` | 双击启动（把 pptx 拖到 bat 上 = 盯该文件；不带参数 = 盯当前目录下最新 pptx） |
| `compare_ref.py` | 样张 vs 成稿并排对比图（输出 `_work/cmp/` + `index.html`） |
| `patch_verify.py` | 改版前后逐页文本比对，未点名页有差异 → 退出码 2 |
| `edits_unread.py` | 网页改动日志 `_live/edits.jsonl` 的未读游标（`--ack` 确认） |
| `versions.py` | 长期版本备份 `_live/versions/` 的查看与恢复 |
| `smoke_test.py` | 冒烟测试（接口 42 项 + headless Edge DOM + 表格/组合/图片单元测试，共 52 项） |
| `preview_ppt.py` | 轻量 PIL 近似预览（查溢出用，非真渲染） |
| `ppt_kit.py` / `template_patch.py` | 绘制小工具（16:9 960×540 模板几何、色板、表格/文本框助手） |
| `_render_worker.ps1` / `_export_slides.ps1` | 常驻 PowerShell 渲染进程 / 一次性兜底导出（PowerPoint COM） |
| `SKILL.md` | 给 Claude Code 的流程说明（做/改 PPT 时读） |
| `_work/` | 校徽、校训等模板素材 |

---

## 安装

**作为 Claude Code skill：**
```bash
git clone https://github.com/<你>/ppt-report-skill.git ~/.claude/skills/ppt-report
```
（Windows 下 `~/.claude/skills` 可以是目录联接；本仓库即 skill 本体。）

**或直接当工具用**：`git clone` 到任意目录即可，脚本只依赖本目录内的文件。

### 依赖
```bash
pip install python-pptx Pillow
```
- PowerShell（Windows 自带）+ Microsoft PowerPoint（桌面版）
- 运行 `smoke_test.py` 里的浏览器 DOM 检查会用到 Edge（默认路径 `C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe`）

---

## 快速上手

```bash
# 盯一份 pptx（自动打开浏览器 http://127.0.0.1:8765/）
python live_preview.py "path\to\deck.pptx"

# 或盯一个目录里最新的 pptx
python live_preview.py --dir "path\to\汇报"
```
也可以双击 `实时预览.bat`，或把 pptx 拖到 bat 上。

参数：`--port 8765`、`--no-open`、`--interval 0.06`。

### 其它工具
```bash
python compare_ref.py deck.pptx --ref "样张目录或通配符" --pairs "1=1,2=3"
python patch_verify.py before.pptx after.pptx --expect "4,7"
python edits_unread.py [--file deck.pptx] [--ack] [--all]
python versions.py list deck.pptx
python versions.py restore deck.pptx --last
python smoke_test.py
```

---

## 说明

- `SKILL.md` 里的 `<汇报目录>`、`<技能目录>`、`<python>` 是占位符，按自己的机器路径替换即可（本文档与脚本不包含任何个人路径、账号或密钥）。
- 网页编辑器状态存在技能目录下的 `_live/`（被 `.gitignore` 忽略）：渲染缓存、撤销备份、长期版本快照、锁定配置、编辑日志。
- 旧的 `preview_ppt.py` 是 PIL 近似渲染（查溢出用）；真正的渲染走 PowerPoint COM（`_render_worker.ps1` 是常驻进程，已设置 UTF-8 通道与无窗口启动）。
- 校徽/校训等素材位于 `_work/`，可按自己的学校替换；默认锁定规则按「整页背景图 / 左上角小 logo / 校训文字」识别。
