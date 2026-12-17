---
name: ppt-report
description: 做 / 改 PPT 的固定流程（以项目汇报流程为主线，融合 nature-paper2ppt 的读论文 / 设计 / 自查步骤）：选模板 → 读材料 → 出大纲确认 → 3 页样板 → 逐页生成 → 实时预览网页里一起改 → 验收交付。任何「做 PPT / 用这些材料做汇报 / 论文做 PPT / 改某一页」之前先读本文件。
---

# PPT 制作流程（统一版：汇报流程为主线）

> 本目录同时就是 skill `ppt-report` 的本体：`~/.claude/skills/ppt-report` 是指向这里的**目录联接**（junction）。
> `SKILL.md` 全盘只有这一份，**不要再复制第二份**；改这里就等于改 skill。

所有 PPT（项目汇报、论文汇报；新做、修改）都走这一条线。
工作区：**`<汇报目录>\`**（每个项目一个文件夹）。材料、脚本、产出全部放在项目文件夹里，不往根目录丢。

其中标注「**论文素材**」的补充步骤来自 `~/.claude/skills/nature-paper2ppt\`（详见 §7），只在素材是一篇论文时启用，其余一律按主线走。

**总览**

| 步骤 | 做什么 | 产物 | 通过条件 |
|---|---|---|---|
| 1 | 选模板 | 设计规范 `design_md` / 模板文件 | 用户已选定模板 |
| 2 | 项目文件夹 | 目录路径 | 材料都在里面 |
| 3 | 读材料 | 素材清单 | 关键信息不遗漏 |
| 4 | 出大纲 | 页面清单表 | **用户确认** |
| 5 | 生成与修改 | pptx | 逐页检查通过 |
| 6 | 验收交付 | 验收记录 + 交付说明 | §8 清单通过 |

**步骤 4 之前不动手做页。** 大纲没确认就生成，返工成本最高。

**铁律（全流程）**

- 先方案/大纲确认再动手；先 3 页样板再铺开
- 修改：复制最新版 → 就地打补丁 → 校验 → 删上一版；**用户手改过的页永不重生成**；只动点名的页；没点名的页逐字比对一秒不差
- 改稿阶段先起实时预览（§5.2）
- 不臆造：数字/内容必须能在材料里找到出处；拿不准先问

---

## 1. 第一步：选模板

### 1.1 默认走 islide

用户没有指定模板时，调用 `islide` skill：

1. 加载 skill `islide`，读它的 `SKILL.md`
2. CLI 路径：`~/.claude/skills\islide\scripts\islide.py`
3. 自检：`python "<CLI>" version`，`code == 0` 且版本与 skill 一致才继续
4. 建会话：`python "<CLI>" session create --query "<主题关键词>"`
5. 把返回的 `select_url` 在浏览器打开，让用户选模板并提交
6. 拉取：`python "<CLI>" session fetch <session_id> --wait 120`
7. 读 `data.design_md`：配色、字体字号、网格留白、版式构图、图形与图表风格

**失败处理**：创建失败或 `expired`/`cancelled`，说明原因，**不自动重试**；需要重建会话先征得用户同意。`pending` 不算正文，继续等同一会话。**islide 不可用/离线/网络失败时：提醒用户自己选一个本地模板文件**（`汇报\模板与参考\` 或用户指定的 .pptx/截图），然后按 §1.2「用户指定模板」走。用 islide 拉到的参考样张存到该项目 `<项目>\_work\ref\`（供 compare_ref.py 对比用）。

### 1.2 用户指定模板

- **给 .pptx**：用 python-pptx 读主题色、字体、母版版式；需要看效果就转图
- **给图片/截图**：按参考图提取配色、字号层级、构图
- **给模板名**：在 islide 里按名字搜

### 1.3 只取风格，不搬内容

| 取自模板 | 取自材料 |
|---|---|
| 配色、字体、字号层级 | 每页讲什么 |
| 网格、留白、构图 | 文案、数字、数据 |
| 图形语言（流程图/卡片/图标） | 对象主体（放什么图、什么设备） |
| 图表与表格样式 | 章节与页序 |

模板里的示例文字、品牌、图片**不进成品**。用户明确说「照这个模板复刻」时才例外，且只复刻他点名的部分。

> 判断法：把模板里的对象换掉后设计逻辑仍成立 → 那是内容，换；换掉就不成立 → 那是风格，留。

### 1.4 模板必须打开看，不能只读文字规范

**这是硬要求，不是建议。** `design_md` 只是索引，真正的好看藏在模板的每一页里。

1. `session fetch` 返回后，**必须下载 `file_url` 的模板原件**，并**逐页看 `reference_images[]` 的全部样张**（用户选定模板即视为要求按模板做，不算"擅自看参考图"）
2. 整理出「版式清单」再看下一步：

```
页面类型：封面 / 目录 / 章节页 / 概念页 / 流程图页 / 对比页 / 数据页 / 结尾
每类记：装饰元素（色块、线条、圆、图标、编号）、图片处理（裁切、蒙版、比例）、
        留白比例、标题位置、正文密度
```

3. `design_md` 里写了「参考 S2–S16」的，**S2–S16 就是必看页**，不能拿抽象规则代替
4. 只看文字规范就动手 = 用文字描述重画一张图，必然阉割

---

## 2. 第二步：项目文件夹

1. 用户在 `汇报\` 下新建文件夹（如 `项目A\`），把材料放进去；**后续所有读写都在这个文件夹里**
2. 确认路径，产出也放这里，命名：`<项目>-<主题>-vN.pptx`（如 `项目A-说明-v1.pptx`）
3. 临时脚本、生成的图放 `_work\` 或 `assets\`，不散在根上
4. 文件夹不存在就提示用户建，或问一句再建，不自己另起目录

---

## 3. 第三步：读材料

先列文件清单，再按类型读：

| 类型 | 读法 |
|---|---|
| `.docx` | python-docx 读段落 + 表格，保留标题层级 |
| `.doc` | 先转 docx 或文本再读 |
| `.pdf` | 抽文字；扫描件按页转图读 |
| 图片 | 直接看，判断是示意图 / 截图 / 数据图 / 照片 |
| `.xlsx` / `.csv` | 读表头、关键行列 |
| 旧 `.pptx` | 读每页标题和结构，用作内容参考 |

**论文素材**（当材料是一篇论文/阅读笔记时，在主线读法上追加）：

1. 判论文类型 `paper_type`（discovery 发现/机理 · methods 方法/算法 · resource 数据/资源 · clinical 临床 · materials 材料/工程 · review 综述），按 `~/.claude/skills/nature-paper2ppt\manifest.yaml` 的 `detect` 提示，选主导论证的那个弧；**一行告诉用户**再往下走
2. 只读对应的 `static/fragments/paper_type/<type>.md`（叙事弧 + 默认页面结构），不要全读
3. 建**术语表**（`nature-shared/core/terminology-ledger.md`）：模型名、基因/蛋白名、数据集、指标、缩写整份统一
4. 需要方法/设计/自查细则时按需读 `references/design-and-layout.md`、`figure-assets.md`、`self-review.md`

**产物：素材清单**

```
可用图：fig1.png（布局图）、fig2.png（流程图）
需重画：数据图（原图糊/配色不一致）
缺    ：xx 的现场照片
关键数字：600×48、10 px、30 px、5 px
```

**不臆造**

- 材料里没有的内容不加
- 必须补的解释性文字（术语、单位换算）单独标注，并在交付时说明
- 拿不准的先问，不猜

---

## 4. 第四步：出大纲

用一张表给用户看，**等确认后再动手**：

| 页 | 标题 | 这一部分讲什么 | 素材 / 图 | 备注 |
|---|---|---|---|---|
| 1 | 封面 | 题目、汇报人、日期 | — | |
| 2 | 画布尺度 | 五个关键尺寸 | 布局图 + 尺寸标注 | — |
| 3 | … | … | … | … |

**大纲规则**

- 一页一个论点，标题就是结论句
- 每页要点 3–6 条，超过就拆页
- 覆盖材料里所有关键信息，不遗漏、不重复
- 建「数字清单」：同一组数字整份只详细讲一次
- 页数按场合定：组会 10 分钟 10–13 页，20 分钟 18–24 页；答辩 25–35 页
- 用户改了大纲，按改后的执行，不自作主张加回
- **论文素材**：按 §3 选中的 `paper_type` 叙事弧组织页序；页面清单同时充当「中文方案」，同样等用户确认

---

## 5. 第五步：生成与修改

### 5.1 生成

1. **先做 3 页样板**（封面 + 一页正文 + 一页图表），用户确认「就是这个感觉」再铺开。样板必须是**三种不同的版式**，不是同一骨架换内容
2. 按 §1.4 的「版式清单」逐页选型：概念页用概念页的构图，流程页用流程页的构图，不套统一模板；版式吃不准/内容密集时参考 nature `references/design-and-layout.md`（视觉节奏、反模板、单页文字预算）
3. 逐页生成：先搭骨架（标题、图形位置），再填文字；**模板里的装饰元素（色块、线条、编号、圆、图标）要复刻**，不能只搬配色
4. 选图/裁图/查图清晰度参考 nature `references/figure-assets.md`
5. 内容页至少用 3 种不同版式；连续三页长得一样就是偷懒，返工
6. 每页做完检查：文字有没有溢出、图有没有压字、字号是否统一
7. 生成第一版 pptx 后（以及大改后）跑一次质量审计：
   ```
   <python> ~/.claude/skills/nature-paper2ppt\scripts\audit_pptx_quality.py <pptx路径>
   ```
   查越界、文字过载、AI 模板腔、图片裁切/过小、近似对齐；**高危项必修**，修完复跑
8. 全部做完按 §5.3 验收

### 5.2 修改（含实时预览）

- **克隆最新版 → 就地打补丁 → 校验 → 删上一版**，文件夹里只留一份最新
- **用户手改过的页，永不重生成**；只动他点名的页
- 只 `clear_slide` 目标页，其余页一个 shape 都不碰
- 改完逐页文本比对：没点名的页必须一字不差 —— 用 `patch_verify.py <改前> <改后> --expect "<改动页>"` 跑，退出码 2 就是越界改了，必须修
- **改页前先起实时预览**（用户不用开 PowerPoint 等）：
  ```
  "<python>" "<技能目录>\live_preview.py" "<当前pptx路径>"
  ```
  后台运行：它盯住该文件，一被保存就用 PowerPoint COM 真渲染成 PNG，浏览器页面自动刷新并标出"改动页"。
  **网页里用户也能直接改**：点选对象（**Shift+点击可多选（可跨页）**：多选后拖动=整体移动、方向键=整体微调、对齐按钮按页内包围盒对齐 左/横中/右/顶/纵中/底）/ 改文字（按段落，保留 run 格式；**双击文字对象可就在页面上就地编辑**，点别处自动保存、Esc 取消；右侧文本框改完点别处/切对象也会自动保存，不用点「应用文字」）/ 改格式（字号·加粗·斜体·颜色·字体·对齐；在文本框里选中部分文字则只改选中部分，后端拆 run 做富文本）/ 拖拽移动 / 拖右下角缩放 / 方向键微调（Shift ×10）/ 删除（面板按钮或 Delete 键，多选时批量删，可撤销）/ 锁定对象（锁定后页面里选不中，防止误拖；`POST /api/lock`，状态存 `_live\locks.json`，按「pptx 绝对路径|页|形状名」记，对象列表左侧 🔒 可解锁，不进撤销栈、不改 pptx；**背景整图、左上角校徽/校名、校训「忠信笃敬」默认锁定**，可在列表里手动解锁——存成显式 False）/ **层级**（置顶/上移/下移/置底）/ **复制对象** / **新增文本框、矩形** / **替换图片**（选中图片→替换图片→选本地文件；按新图比例居中放进原框，不拉伸）/ **改表格**（选中表格→面板出单元格网格；改单元格文字、点单元格后用格式按钮改该格字号/颜色等、＋行/－行/＋列/－列 都改末尾行列）/ **组合**（选中组合→面板逐个列出子对象文字框可改字；**取消组合**按钮把组合拆开成普通对象，之后可单独选中/移动/改格式）/ **页面操作**（＋新页=末尾追加空白页并自动从第 1 页复制默认锁定的模板元素（背景/校徽/校训）/ 上移 / 下移 / 删本页）/ Ctrl+Z 撤销（最多 30 步）/ Ctrl+S 保存。修改由 `POST /api/edit`（op = text / format / geom / geom_many / delete / delete_many / zorder / copy / add_text / add_rect / replace_image / table_cell / table_add_row / table_del_row / table_add_col / table_del_col / table_format / group_text / ungroup / page_add / page_delete / page_move / undo，format 可带 start/end 字符偏移）经 python-pptx 直接写回磁盘 pptx，会触发重渲染；`GET /api/shapes?slide=N` 给网页提供对象坐标和格式信息。网页改的备份在 `_live\undo\`；外部（AI）一改文件，撤销栈自动清空。用户每次网页保存都会往 `_live\edits.jsonl` 追加一行（带 `file`=pptx 文件名、op、页、对象序号与名称、内容/坐标/格式字段）——**AI 接手前先跑 `edits_unread.py`（列出所有文件的未读；`--file <pptx名>` 只看某个文件），处理完跑 `edits_unread.py --ack`（或 `--ack --file <pptx名>`）推进游标**（游标按文件分别记，换 deck 不会互相吞未读）；磁盘上的 pptx 本身就是实时最新状态。**长期版本备份**：每次网页保存和 AI 改文件后，live_preview 会把当时文件存一份到 `_live\versions\<文件名>\<时间>_web|ext.pptx`（留最近 30 份；内容与最新一份相同不存；网页连续编辑 3 秒内只留一份，避免被高频操作冲掉）；`versions.py list <pptx>` 查看、`versions.py restore <pptx> <备份名|--last>` 恢复（恢复前自动存一份 before_restore）。旧版网页撤销栈（30 步）重启/AI 改文件清空，历史找 versions。`_live` 会自动清理（edits.jsonl 超 800KB 截留最近 3000 行、临时文件、超出保留数的渲染/备份目录）。
  同一时间只跑一个（端口 8765 被占用时脚本会自动改为只打开页面）。用户也会自己双击 `实时预览.bat`（不带参数=自动盯 汇报\ 下最近的 pptx；把 pptx 拖到 bat 上=盯那个文件）。
  注意：预览的是**磁盘上的文件**，用户在 PowerPoint 里没保存的手改看不到；AI 报"改好了"之前文件必须已保存。用户若在 PowerPoint 里开着同一个文件，网页保存会报"文件被占用"。
  **启动 / 冲突处理（固定做法，别临场发挥）**：
  1. 先查：`curl -s http://127.0.0.1:8765/api/state`
     - 返回的 `pptx` 就是当前要改的文件 → **直接复用**，不重启、不再开浏览器；
     - 没响应 → 拉起（会弹「PPT 实时预览」cmd 窗，并自己开一次浏览器）：
       ```
       powershell -NoProfile -Command "Start-Process -FilePath '<技能目录>\实时预览.bat' -WorkingDirectory '<技能目录>'"
       ```
       （bat 不带参数=自动盯 汇报\ 最新 pptx；要盯指定文件用第 3 条）
     - 在跑但盯的是另一个 pptx → 按第 3 条换目标。
  2. **只开一次浏览器**：live_preview.py 启动时自己会 `os.startfile('http://127.0.0.1:8765/')`，**不要再额外用浏览器/webbrowser 打开**，否则两个标签页。用户已有标签页会自动重连；页面结构更新过才需要提醒用户按 F5。
  3. **换目标（不弹新标签页、不弹 PowerShell 黑窗）**：
     ```
     <python> -X utf8 -c "import json,urllib.request,subprocess,time,os; base='http://127.0.0.1:8765'; st=json.loads(urllib.request.urlopen(base+'/api/state').read().decode('utf-8')); own=subprocess.run(['powershell','-NoProfile','-Command',\"(Get-NetTCPConnection -LocalPort 8765 -State Listen -ErrorAction SilentlyContinue | Select-Object -First 1).OwningProcess\"],capture_output=True,text=True).stdout.strip(); own.isdigit() and subprocess.run(['taskkill','/F','/PID',own],capture_output=True); subprocess.run(['powershell','-NoProfile','-Command',\"Get-CimInstance Win32_Process -Filter \\\"Name='POWERPNT.EXE'\\\" | Where-Object { \$_.CommandLine -like '*/AUTOMATION*' } | Stop-Process -Id \$_.ProcessId -Force -ErrorAction SilentlyContinue\"],capture_output=True); time.sleep(1.5); subprocess.Popen([r'<python>','live_preview.py',NEW_PPTX,'--no-open'],cwd=r'<技能目录>',stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL,creationflags=0x00000008|0x00000200,close_fds=True)"
     ```
     （把 `NEW_PPTX` 换成新 pptx 的绝对路径；`--no-open` + DETACHED 隐藏启动；之后轮询 `/api/state` 到 `ready:true`）
  4. 重启会清空网页撤销栈（`_live\undo\`）并让已打开的页面停留在旧 JS，**要告诉用户按 F5**；已保存进 pptx 的改动不受影响。
  5. 渲染子进程（worker / 兜底 PowerShell）必须带 `CREATE_NO_WINDOW`，不得弹黑窗；worker ps1 必须设 UTF-8 控制台编码。
- 交付说明固定格式：

```
文件：项目A-说明-v2.pptx
改动：p4、p7（图放大；补一句结论）
未动：p1–p3、p5–p6、p8–p9（逐字比对通过）
```

### 5.3 验收

- 重新打开 pptx：能读、页数对
- 无形状超出页面（右 ≤ 932、下 ≤ 496）
- 每页内容都能在材料里找到出处
- 模板配色/字号没有漂
- 质量审计脚本（§5.1 第 7 步）无高危项 — 至少对论文/内容密集的 deck 必须跑
- **论文素材**/内容密集 deck 另按 nature `references/self-review.md` 走自查分级

---

## 6. 设计执行

- 严格用 `design_md` 里的值：背景色、主色、强调色、字体、字号层级
- 中文 **Microsoft YaHei**，西文 **Arial**（模板另有规定按模板）
- 强调色只标重点（关键节点、步骤、数字），不铺满页面
- 图形优先于卡片墙：流程用流程，层级用层级，对比用对照
- 图至少占可用高度 60%，不拉伸、不加边框
- 文字不压图、不压连线、不压标注
- 字号：页标题 26–34 pt，正文 12–16 pt，注释 9–11 pt（按模板微调）
- 一页文字总量控制在 120 字以内（引用页除外）
- 排版吃不准时参考 nature `references/design-and-layout.md`（版式原型、留白、反模板设计）

---

## 7. 本机工具与环境

| 用途 | 解释器 / 工具 |
|---|---|
| 生成 pptx | `<python>`（python-pptx） |
| 画图（matplotlib） | `<python（带 matplotlib）>`（有 matplotlib，无 pptx） |
| 预览（近似） | `<技能目录>\preview_ppt.py`，输出 `_preview\sNN.png` |
| **实时预览（真渲染 + 可编辑）** | `<技能目录>\live_preview.py`（用 `<python>`，有 python-pptx），常驻 PowerShell 渲染进程 `_render_worker.ps1` 持有 PowerPoint COM（`_export_slides.ps1` 为一次性兜底），浏览器 `http://127.0.0.1:8765/`；也装了 `实时预览.bat`。**网页编辑只重导被改的那一页**（实测 ~0.25 s 出图；页面 0.15 s 轮询 + 局部刷新 + 拖动/方向键有"幽灵图层"零延迟预览），外部（AI）保存才整份重渲染。注意 `_render_worker.ps1` 必须设 UTF-8 控制台编码，否则中文路径乱码会让 worker 失败退回慢的兜底脚本 |
| 论文素材参考库 | `~/.claude/skills/nature-paper2ppt\`（**只是参考资料目录，不是 skill**；原 SKILL.md 已改名 `REFERENCE.md`，不会再出现在技能列表里）：`REFERENCE.md`（论文模式说明）、`manifest.yaml`（paper_type 判定 + 加载清单）、`static/core/`（principles / toolchain / workflow / output-and-quality）、`static/fragments/paper_type/`（六类叙事弧）、`references/`（design-and-layout / figure-assets / self-review）、`scripts\audit_pptx_quality.py`。按需读，不要每次全读 |
| 样张并排对比 | `<技能目录>\compare_ref.py`（`<python> compare_ref.py <pptx> [--ref "<样张目录或通配符>"] [--pairs "1=1,2=3"]`，`--ref` 默认 `<pptx目录>\_work\ref\`，不给 pairs 则第 i 页对第 i 张）：成稿页用 PowerPoint COM 真渲染，和样张拼成左右对比图，输出 `<pptx目录>\_work\cmp\cmp_pNN_vs_SNN.png` + `index.html` |
| 编辑日志游标 | `<技能目录>\edits_unread.py`（列出未读；`--file <pptx名>` 只看某文件；`--ack` 推进游标，可加 `--file`；游标 `_live\edits_cursor.json` 按文件记） |
| 长期版本备份 | `<技能目录>\versions.py list <pptx>` / `versions.py restore <pptx> <名|--last>`；备份在 `_live\versions\`（内容相同不重存、网页连续编辑 3 秒内只留一份） |
| 编辑器冒烟测试 | `<技能目录>\smoke_test.py`（临时副本 + 端口 8799；接口 42 项 + headless Edge DOM 渲染检查 + 表格/组合/图片/新页模板单元测试；改 live_preview.py 的前端/接口后跑一次，应全过） |
| 改版文本比对 | `<技能目录>\patch_verify.py <改前.pptx> <改后.pptx> --expect "4,7"`：逐页抽文字比对，未点名的页有任何差异 → 退出码 2 并列出差异行；改完必跑 |

已知坑：

- **实时预览走 PowerPoint COM**（`本机 PowerPoint`，已实测可用：9 页导出 1920×1080 PNG 约 2 秒），是真渲染；**旧的 `preview_ppt.py` 是 PIL 近似**：不画连接线/箭头、圆角、真实字体度量，只适合快速查溢出
- 实时预览的 PowerPoint 实例若导致残留进程会自动 `Quit`（仅当启动前本来就没有 POWERPNT.EXE 在跑）；用户自己开着 PowerPoint 时只关闭预览用的那份文档
- 网页编辑改文字按字符 diff 保留每个 run 的格式（加粗词不丢）；但增删段落时，多出来的段会克隆最后一段的格式、删掉的段从末尾删；富文本改格式支持选中部分文字（后端拆 run）；表格单元格、组合内文字可在面板改（表格=网格输入框，组合=子对象文本框）；图片不能改字但可移动/缩放/替换
- 网页里新增/复制/删除/层级/取消组合/表格增删行列/页面操作后形状序号会变（前端会清空选中）；**网页和 AI 不要同时改同一页**（序号可能错位，先后开会话/操作）；改 live_preview.py 的前端/接口后跑 `smoke_test.py` 验证（应全过）
- 表格增删行列只改末尾行/列（克隆最后一行/列再清空文字）；取消组合忽略旋转/翻转，只按缩放+偏移换算
- 控制台 GBK：`print` 中文可能乱码，写 UTF-8 日志或用 `PYTHONIOENCODING=utf-8`
- matplotlib 中文字体设 `SimHei`，否则方块
- `add_slide` 会带占位符，先 `clear_slide`

---

## 8. 交付清单

- [ ] 模板风格统一（配色、字体、字号）
- [ ] 大纲里的每一页都做了，没有漏
- [ ] 每页一个论点，要点不超过 6 条
- [ ] 图的尺寸够大，没有拉伸/压字
- [ ] 数字不重复
- [ ] 文件能打开、页数正确、无溢出
- [ ] 交付说明写清：文件名、改动页、未动页
- [ ] **附「与模板的差异说明」**（见 §9），没写视为没交付
- [ ] 质量审计脚本跑过、无高危项（论文/内容密集 deck 必查）

---

## 9. 反偷懒自查

> 用户原话：「你这做的太偷懒了」。这一节就是防这个。

交付前逐条打勾，任何一条没做到都不许说"做好了"：

- [ ] **模板原件下载了吗？** `file_url` 的 .pptx 有没有真的打开
- [ ] **参考样张逐页看了吗？** `reference_images` 是 16 张就看了 16 张，不能只看封面
- [ ] **版式清单写了吗？** 模板有哪几种页面类型、每类什么装饰，列得出来吗
- [ ] **内容页用了至少 3 种版式吗？** 翻一遍缩略图，有没有"同一个模子套到底"
- [ ] **模板的装饰元素复刻了吗？** 封面、章节页、结尾页的线条/圆/色块/编号，不是只搬了配色
- [ ] **并排对比了吗？** 跑 `compare_ref.py <pptx> --ref "<样张>"` 生成左右并排对比图（`_work\cmp\index.html`），逐对看并说得出差在哪
- [ ] **论文素材**：术语表建了吗？`paper_type` 告诉用户了吗？审计脚本跑了吗？

**交付时必须附一段差异说明**：

```
对照模板：S1 封面 / S3 概念页 / S5 流程页
已复刻：配色、封面超大底字、红色短线、编号体系
简化：模板的 XX 装饰因内容密度未采用（原因）
未复刻：XX 页的图片处理（原因 + 是否需要补）
```

不写差异说明 = 自己也不知道哪里缺了 = 偷懒。
