---
name: red-ppt
description: 生成"朱漆红框 + 宣纸底纹"风格的中文演示文稿：原生可编辑文字、35 个红蓝版式组件、书法艺术标题、章节配图插槽，适合思政主题报告、党课、年度汇报、课程讲授等庄重场合。当用户要做红色/中式/庄重风格的 PPT、要求"红金配色 + 版式库 + 可编辑"，或需要把提纲、调研稿、讲稿直接排成 deck 时使用。
---

# 朱漆红框演示文稿（通用 Skill）

把一份 `content.json` 变成 16:9 的 `.pptx`：朱漆红框、宣纸底纹、金线与角饰固定不变；正文全部是原生可编辑文本；版式来自 35 个已清洗的红蓝组件；标题可用书法艺术字；章节页与重点页可插入 AI 生成插图。

这个 Skill **与内容无关**：组件里没有主题名词、没有固定行业、没有品牌或作品名称，示例内容只用来演示结构。换主题只需换 `content.json`。

## 何时用 / 何时不用

用：思政主题报告、党课、理论学习汇报、年度总结、课程讲授、方案评审——需要庄重、克制、红色调、并且后续还要改文字。

不用：需要炫技动效、需要 4:3、需要英文排版为主、需要照片墙式杂志排版。

## 三步出稿

```bash
cd ~/.omp/agent/skills/red-ppt

# 1) 写内容（复制示例改）
cp examples/content.example.json my-content.json

# 2) 生成 deck（第一遍：插图位置是虚线占位框）
node scripts/build.mjs my-content.json --out out/deck.pptx

# 3) 自检 + 渲染缩略图（必做）
node scripts/qa.mjs out/deck.pptx --render out/qa
open out/qa/sheet.png
```

第二遍（可选，插入 AI 插图）：见 [配图流程](references/illustration.md)。

```bash
node scripts/build.mjs my-content.json --out out/deck.pptx --images out/images
```

## 版式清单

| layout | 用途 | 关键字段 |
|---|---|---|
| `cover` | 封面 | `title` `subtitle` `presenter` `date` `artTitle` |
| `agenda` | 目录（3–9 条，自动均分） | `items[{title,desc}]` |
| `section` | 章节扉页 | `number` `title` `subtitle` `artTitle` |
| `bullets` | 要点页（2–8 条，自动字号） | `lead` `bullets[{head,text}]` |
| `highlight` | 单句结论页 | `statement` `points[]` |
| `image-text` | 图文页（左文右图/左图右文），可放照片或视频 | `body` `bullets[]` `imageSide` `photo` `video` |
| `gallery` | 图片墙/作品时间线（2–6 张） | `items[{image,year,caption}]` |
| `evidence` | 证据页：大数字 + 整幅原图 | `numbers[]` `photo` `note` |
| `component` | 版式库组件页（主力） | `component` `title` `slots{}` |
| `closing` | 结尾页 | `title` `subtitle` |

每页都可加 `notes`（演讲备注）、`background`/`motifs`/`ribbonSide`（局部覆盖底色与纹样）。完整字段见 [内容格式](references/content-schema.md)。

## 选组件

`references/components.md` 是 35 个组件的完整目录（id、结构、容量、槽位上限、预览路径）。速查：

| 想表达 | 选 |
|---|---|
| 并列指标 / 概览 | `c01` `c10` `c28` |
| 阶段推进、路线图 | `c02` `c07` `c16` `c26` |
| 循环、闭环 | `c13` `c20` `c21` |
| 阶梯、递进、漏斗 | `c14` `c15` `c23` `c35` |
| 对照、双栏 | `c03` `c04` `c18` `c24` |
| 矩阵、四象限 | `c06` `c31` |
| 时间轴、排期 | `c12` `c34` |
| 因果分析 | `c32` `c29` |
| 数据看板 | `c27` `c30` `c17` |
| 清单、卡片组 | `c05` `c08` `c33` |

先看 `assets/components/previews/_sheet.png` 总览，再看单张预览。组件槽位按阅读顺序编号 `s01…`，`group` 只是邻近聚类的提示（同一张卡片上的槽位通常同组），**填的时候以上表的 `maxChars`/角色为准**：`label` 是短标签（4–8 字），`body`/`caption` 才是说明文字。宁可少填一个次要槽位，也不要把长句塞进短标签。

## 真实素材

不是所有插图都要 AI 生成。手上已有照片、示意图、原表时直接用：

底板可以是内置的（`background: balanced|minimal`），也可以直接给一张成品底图（已有统一版式时）：

```json
"meta": { "backgroundImage": "素材/固定底板.png" }
```

```json
"photo": { "file": "素材/原表.png", "card": true, "caption": "表源：…" }
"video": { "file": "素材/片段.mp4", "caption": "现场回应（42 秒）", "source": "视频来源：…" }
```

`file` 相对 content.json；照片等比缩放不裁切，`card:true` 给白底截图加纸白卡片；视频自动抽首帧做封面、点击播放、保留原声（需要 ffmpeg）。封面/结尾可放标识：`meta.logo`。

## 内容写作规则（决定成稿质量）
中文页面文案与讲稿建议配合 `humanizer-zh`（可选的配套 Skill，不随本仓库分发）：先读取 `skill://humanizer-zh`；若本会话尚未发现新安装的 Skill，读取同级目录 `../humanizer-zh/SKILL.md`；未安装则按下列规则自行检查。

- **页面文案**：依据用户材料起草，再按 Humanizer-zh 检查空话、重复与模板化表达；保持简洁，但不为塞进版式删掉独立信息或关键限定。
- **讲稿与备注**：在页面文案之外补足材料已有的解释和衔接，按适合口头讲述的语气润色；不把讲稿写成逐条朗读页面，也不虚构经历或事例。
- **保真复核**：保留事实、数字、版本、时间、范围、否定、确定程度和来源；正式术语及原文引语不得为追求“自然”而改义。Humanizer-zh 不替代资料核实，也不用于承诺通过 AI 检测。
- **改稿顺序**：核对材料 → 起草 → Humanizer-zh 润色 → 回查原材料 → 检查页面长度与排版。仅在用户要求改稿时修改现有 PPT 或讲稿文件。


1. **一页一个判断**。标题写结论，不写"关于……的说明"。
2. **槽位别填满**。组件给的容量是上限；留白比塞满好看。超长会被 QA 报 `slot-over-length`。
3. **数字优先**。能量化就用数字，组件里的"数字"槽位专门放数值。
4. **每页正文 ≤ 450 字**，超过 QA 报 `slide.dense`。
5. **组件页标题 12–18 字**，两行以内；标题由 build 原生绘制，不要写进槽位。
6. **章节页只放一句副标题**，其余交给插图。
7. 中英文之间不加空格由字体处理；不要手写 `**加粗**` 之类标记，槽位是纯文本。

## 视觉系统（不要改，改了就不协调）

- 朱漆红 `#B51D25` 系、古金 `#C9A227`、宣纸 `#F7F2E8`、墨蓝 `#1F3A5F`。
- 正文微软雅黑，标题微软雅黑 Bold；书法标题由艺术字渲染成图片。
- 安全区：左右 110px、上 90px、下 70px（1920×1080 设计空间）；标题带 y 90–180；内容区 y 200–985。
- 每页只有一条金色细线 + 一个红色短标；不要加额外装饰条。
- 详见 [设计规范](references/design.md)。

## 命令

```bash
node scripts/build.mjs <content.json> [--out deck.pptx] [--images dir] [--strict] [--fit] [--report r.json]
node scripts/qa.mjs <deck.pptx> [--render dir] [--strict-samples] [--json r.json] [--max-warnings n]
node scripts/qa.mjs --self-test            # 校验 QA 自身
node scripts/make-background.mjs --preset balanced --motifs mountain-sun --out bg.png
node scripts/illustrate.mjs prompt --role section --subject "..."   # 打印生图参数
node scripts/illustrate.mjs process --in a.png --out b.png --mode key-white
node scripts/prepare-components.mjs        # 从 assets/source 重新生成组件库（约 50s）
node scripts/make-docs.mjs                 # 重新生成 references/components.md
node scripts/test-assets.mjs               # 背景/艺术字/插图处理自检
```

## 硬性验收

交付前必须：`qa.mjs` 0 error；打开 `out/qa/sheet.png` 逐页看过；确认没有占位文字（`示例`/`配图占位`）留在正文；确认页脚没有压到朱漆边框。

## 依赖

Node ≥ 22；首次使用先在 Skill 目录执行 `npm install`。渲染缩略图需要 LibreOffice（`scripts/lib/render.mjs` 自动探测，或设 `RED_PPT_SOFFICE`）。字体已随仓库放在 `assets/fonts/`，只用于生成艺术字 PNG 和渲染预览；pptx 内文字使用系统字体名。安装与重装见 [环境](references/setup.md)。

## 排错

| 现象 | 原因 / 处理 |
|---|---|
| `LibreOffice not found` | 装 LibreOffice 或设 `RED_PPT_SOFFICE=/path/to/soffice`；只影响预览渲染，不影响出 pptx |
| `unknown component` | 组件 id 写错，查 `references/components.md` |
| `slot key not found` | 槽位编号写错，按目录里该组件的表格填 |
| 文字溢出告警 | 缩短文案，或加 `--fit` 自动缩两档字号 |
| 插图没出现 | 文件名必须是 `out/images/<id>.png`，且第二遍要带 `--images` |
| 页脚压在边框上 | 不要手改 y 坐标；页脚区是预留的 994–1036 底部边距 |
