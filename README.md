# red-ppt：朱漆红框 · 宣纸底纹 中文演示文稿生成器

把一份 `content.json` 变成 16:9 的 `.pptx`。朱漆红框、宣纸底纹、金线与角饰固定不变；**正文全部是原生可编辑文本**；版式来自 35 个已清洗的红蓝组件；标题可选书法艺术字；章节页与重点页可插入 AI 生成的插图。

适合思政主题报告、党课、理论学习汇报、年度总结、课程讲授、方案评审等庄重场合。它与内容无关：组件里没有主题名词、行业或品牌，换主题只换 `content.json`。

![14 页示例缩略图](examples/example-sheet.png)

## 目录

- [特点](#特点)
- [快速开始](#快速开始)
- [作为 AI Skill 使用](#作为-ai-skill-使用)
- [content.json 写法](#contentjson-写法)
- [10 种页面版式](#10-种页面版式)
- [35 个组件](#35-个组件)
- [真实照片、视频与自带底板](#真实照片视频与自带底板)
- [AI 配图（两遍流程）](#ai-配图两遍流程)
- [底纹、纹样与艺术字](#底纹纹样与艺术字)
- [自检 qa.mjs](#自检-qamjs)
- [命令参考](#命令参考)
- [排错](#排错)
- [目录结构](#目录结构)
- [重新生成组件库](#重新生成组件库)
- [协议与第三方素材](#协议与第三方素材)

## 特点

- **可编辑**：标题、正文、图表数据都是 PowerPoint 原生对象，拿到成稿可以直接在 PowerPoint / WPS 里改字，不是整页贴图。
- **固定视觉系统**：朱漆红 `#B51D25`、古金 `#C9A227`、宣纸 `#F7F2E8`、墨蓝 `#1F3A5F`。作者只写内容，坐标、字号、配色由构建器决定。
- **35 个版式组件**：指标、路线图、循环、漏斗、矩阵、时间轴、鱼骨、甘特等，按槽位填文字即可。
- **书法艺术字**：封面、章节页、结尾页的标题可渲染成带金/红阴影的书法图片，不依赖收件人电脑装字体。
- **两遍配图**：第一遍留占位并输出生图提示词，第二遍把图片嵌进去；不配图也能交稿。
- **自带质检**：溢出、重叠、残留占位字、字号过小、页面过密等 12 类检查，可渲染缩略图总表。
- **可复现**：文档时间戳固定，同一份 `content.json` 得到同一份 deck。

不适合：炫技动效、4:3 画幅、以英文排版为主、杂志式照片墙。

## 快速开始

### 环境

| 依赖 | 必需 | 说明 |
|---|---|---|
| Node.js ≥ 22.18 | 是 | 已在 24.x 验证 |
| `npm install` | 是 | 安装 `@office-kit/pptx`、`sharp`、`@resvg/resvg-js` 等，约 62 MB，不入库 |
| LibreOffice | 否 | 只有 `qa.mjs --render` 渲染缩略图时需要；没有它也能出 pptx 和做静态检查 |
| ffmpeg | 否 | 只有用 `video` 字段嵌入视频、需要抽首帧时用 |

```bash
git clone <本仓库地址> red-ppt
cd red-ppt
npm install

# 自检（各几秒）
node scripts/test-assets.mjs      # 背景 / 艺术字 / 插图处理
node scripts/qa.mjs --self-test   # QA 检查项本身
```

### 三步出稿

```bash
# 1) 写内容：复制示例再改
cp examples/content.example.json my-content.json

# 2) 生成 deck（第一遍：插图位置是虚线占位框）
node scripts/build.mjs my-content.json --out out/deck.pptx

# 3) 自检；装了 LibreOffice 时加 --render 看缩略图
node scripts/qa.mjs out/deck.pptx --render out/qa
# 打开 out/qa/sheet.png 逐页检查
```

构建报告会列出组件数量、未放置的插图、槽位超长等告警。示例是一份 14 页的完整 deck（封面 / 目录 / 章节 ×2 / 要点 / 组件 ×6 / 结论 / 图文 / 结尾），在本仓库上 3 秒左右构建完成。

交付前的最低要求：

1. `qa.mjs` 0 error；
2. 逐页看过缩略图；
3. 正文里没有残留“示例”“配图占位”；
4. 页脚没有压到朱漆边框。

## 作为 AI Skill 使用

本仓库同时是一个 Skill：`SKILL.md` 是给 AI 助手读的入口，描述何时使用、怎么选组件、写作规则和验收标准。

```bash
git clone <本仓库地址> ~/.omp/agent/skills/red-ppt
cd ~/.omp/agent/skills/red-ppt && npm install
```

目录名必须是 `red-ppt`（助手按目录名注册）。重启会话后，对助手说“用红色庄重风格做一份关于……的 PPT”，它会读 `skill://red-ppt` 并按流程出稿。

可选配套：`humanizer-zh`（中文去模板化润色 Skill，单独安装，不在本仓库内）。`SKILL.md` 的写作规则会优先用它检查页面文案；没装则按规则自行检查。

## content.json 写法

顶层只有两项：`meta`（全局设置）和 `slides`（按顺序出页）。完整字段与校验码见 [`references/content-schema.md`](references/content-schema.md)。

最小可用示例：

```json
{
  "meta": { "title": "汇报", "author": "某某" },
  "slides": [
    { "layout": "cover", "title": "把复杂的事做简单", "subtitle": "年度总结", "presenter": "某某", "date": "2026 年 1 月" },
    { "layout": "bullets", "title": "三件做对的事", "bullets": [
      { "head": "把流程做薄", "text": "删掉三层审批，交付周期缩短一半。" },
      { "head": "把标准做实", "text": "统一口径，跨部门对齐时间下降。" }
    ] },
    { "layout": "highlight", "title": "一句话结论", "statement": "真正的效率来自稳定的节奏，而不是更快的冲刺。",
      "points": ["节奏清晰", "口径一致", "责任到人"] },
    { "layout": "closing", "title": "谢谢", "subtitle": "把每一年过成可以复用的经验" }
  ]
}
```

### meta 常用字段

| 字段 | 默认 | 说明 |
|---|---|---|
| `title` / `author` / `date` | — | 文档属性；封面未写 `presenter` 时用 `author` 署名 |
| `background` | `balanced` | `balanced` 带丝带与纹样；`minimal` 只留框、纸、金线 |
| `motifs` | `[]` | 淡纹样 id，挑 1–2 个 |
| `ribbonSide` | `right` | 竖向丝带：`right` / `left` / `none` |
| `artTextStyle` | `brush-red` | 书法标题风格 |
| `footer` | — | 页脚文字（封面与结尾页不显示） |
| `backgroundImage` | — | 自带底板图片，相对 `content.json`；设置后忽略 `background`/`motifs`/`ribbonSide` |
| `images` | — | AI 插图目录，等价于 `--images` |
| `logo` | — | 标识图片，画在封面左上与结尾页顶部 |

每页还能加 `notes`（演讲备注，写进 pptx 的备注页）和 `background` / `motifs` / `ribbonSide`（只覆盖本页）。

### 写作规则（决定成稿质量）

1. 一页一个判断。标题写结论，不写“关于……的说明”。
2. 槽位别填满。组件给的容量是上限，超长会被 QA 报 `slot-over-length`。
3. 能量化就用数字，组件里的“数字”槽位专门放数值。
4. 每页正文 ≤ 450 字，超过 QA 报 `slide.dense`。
5. 组件页标题 12–18 字、两行以内；标题由构建器原生绘制，不要写进槽位。
6. 章节页只放一句副标题，其余交给插图。
7. 槽位是纯文本，不要写 `**加粗**` 之类标记。

## 10 种页面版式

| `layout` | 用途 | 关键字段 |
|---|---|---|
| `cover` | 封面 | `title` `subtitle` `presenter` `date` `artTitle` `points` |
| `agenda` | 目录（3–7 条，自动均分） | `items[{title,desc}]` |
| `section` | 章节扉页 | `number` `title` `subtitle` `artTitle` |
| `bullets` | 要点页（2–6 条，自动字号） | `lead` `bullets[{head,text}]` |
| `highlight` | 单句结论页 | `statement` `points[]` |
| `image-text` | 图文页，可放照片、视频或插图 | `body` 或 `bullets[]`，`imageSide` |
| `gallery` | 图片墙 / 作品时间线（2–6 张） | `items[{image,year,caption}]` `note` |
| `evidence` | 证据页：大数字 + 整幅原图 | `numbers[{value,unit,label}]` `photo` `note` |
| `component` | 版式库组件页（主力） | `component` `title` `slots{}` |
| `closing` | 结尾页 | `title` `subtitle` |

## 35 个组件

组件页写法：

```json
{
  "layout": "component",
  "component": "c13-five-step-cycle",
  "title": "五个环节的循环",
  "slots": {
    "s01": "调研", "s03": "年度循环", "s04": "五个环节首尾相接，每轮都留下产物。",
    "s05": "把有效做法复制到更多团队", "s06": "小范围验证，控制风险与成本。",
    "s07": "1", "s14": "循环"
  }
}
```

槽位按阅读顺序编号 `s01…`；图表槽位填 `{ "categories": [...], "series": [{ "name": "...", "values": [...] }] }`。每个槽位的角色（`label` 短标签 4–8 字、`body`/`caption` 说明、`number` 只放数值）和 `maxChars` 上限见 [`references/components.md`](references/components.md)；预览总表在 `assets/components/previews/_sheet.png`，单张在 `previews/cNN.png`。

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

<details>
<summary>全部 35 个组件 id</summary>

| id | 名称 | id | 名称 |
|---|---|---|---|
| `c01-three-column-metrics` | 三段指标概览 | `c19-planning-flow-three` | 策划执行流程 |
| `c02-four-stage-roadmap` | 四阶段路径规划 | `c20-loop-operation-diagram` | 运营循环图 |
| `c03-wooden-barrel-two-column` | 双栏短板分析 | `c21-pdca-cycle` | PDCA 四段环 |
| `c04-two-column-strategy` | 双栏策略分析 | `c22-activity-workflow` | 活动策划工作流 |
| `c05-five-step-improvement` | 五步问题改进 | `c23-five-stage-ascent` | 五阶跃升路径 |
| `c06-four-quadrant-focus` | 四象限聚焦 | `c24-dual-engine-split` | 双引擎对照 |
| `c07-ribbon-process-four` | 缎带四步流程 | `c25-workflow-vector` | 工作流程向量图 |
| `c08-challenge-cards` | 挑战卡片组 | `c26-escalating-arrow-steps` | 递进箭头流程 |
| `c09-decision-path-loop` | 决策路径环 | `c27-data-dashboard` | 图表看板 |
| `c10-industry-scale-dashboard` | 行业规模看板 | `c28-data-two-column` | 双栏数据展示 |
| `c11-core-technology-rails` | 核心技术三段图 | `c29-iceberg-model` | 冰山模型 |
| `c12-five-year-timeline` | 五年规划时间轴 | `c30-chart-panel-four` | 四栏图表页 |
| `c13-five-step-cycle` | 五步循环体系 | `c31-quadrant-bubbles` | 四象限气泡图 |
| `c14-five-step-ladder` | 五阶递进阶梯 | `c32-fishbone-diagram` | 鱼骨分析图 |
| `c15-funnel-three-layer` | 三阶漏斗 | `c33-six-gap-list` | 六项差距清单 |
| `c16-process-flow-four` | 四段流程图 | `c34-gantt-schedule` | 甘特排期 |
| `c17-improvement-plan-waterfall` | 改进计划瀑布 | `c35-pyramid-five-level` | 五层金字塔 |
| `c18-half-year-review` | 上下半期对照 | | |

</details>

填槽位的原则：宁可少填一个次要槽位，也不要把长句塞进短标签。`--strict` 要求每个非 `optional` 槽位都填满（适合“不能漏一格”的正式稿）；不加 `--strict` 时空槽位被清空并逐条告警，成稿仍可交付。文字超出 `maxChars` 时加 `--fit` 自动缩两档字号。

## 真实照片、视频与自带底板

不是所有插图都要 AI 生成。手上已有照片、示意图、原表时直接用，路径相对 `content.json`：

```json
"photo": { "file": "素材/原表.png", "card": true, "caption": "表源：…", "alt": "…" }
"video": { "file": "素材/片段.mp4", "caption": "现场回应（42 秒）", "source": "视频来源：…" }
```

- `photo`：等比缩放不裁切，超过 1800 px 会缩小；`card: true` 给白底截图加纸白卡片。可用于 `cover`、`image-text`、`evidence`、`gallery`。
- `video`：MP4（H.264/AAC 最稳），嵌入 pptx，点击播放、保留原声；首帧由 ffmpeg 抽取做封面。只有 `image-text` 布局绘制视频，其他布局会告警并忽略。
- 一页只放一张照片或一段视频；视频旁写清日期与来源。
- 已有统一版式时，用 `"meta": { "backgroundImage": "素材/固定底板.png" }` 整份 deck 换底，按 1920×1080 覆盖裁切。

## AI 配图（两遍流程）

插图不是必须的，但封面、章节扉页、重点页放一张克制的手绘感插图会更有层次。

**第一遍**：在页面里写好插图槽位，构建时留虚线占位框，并输出生图清单。

```json
"illustration": { "id": "sec1", "role": "section", "subject": "a single stone lantern on a quiet path" }
```

```bash
node scripts/build.mjs my-content.json --out out/deck.pptx
# 产出 out/images/manifest.json 与 out/images/PROMPTS.md
```

**生图**：`PROMPTS.md` 里每张图有文件名、比例、后期处理方式和完整英文提示词。用任意生图工具生成，存成 `out/images/<id>.png`。要点：白底或透明底、主体离边至少 8%、图里不要文字、尺寸按清单给的来。

**第二遍**：同一条命令加上 `--images`，构建器对存在的文件做抠白底 / 上色 / 羽化，等比放进占位框；缺失的保留占位框并在报告里列出，不会让整份 deck 失败。

```bash
node scripts/build.mjs my-content.json --out out/deck.pptx --images out/images
```

| `role` | 位置 | 比例 | 默认处理 |
|---|---|---|---|
| `cover` | 封面右侧 | 3:2 | `duotone` |
| `section` | 章节扉页右侧 | 1:1 | `key-white` |
| `highlight` | 重点页右下、图文页一侧 | 1:1 | `key-white` |
| `calligraphy` | 需要书法字时 | 1:1 | `ink` |

`treatment` 可强制为 `ink` / `key-white` / `duotone` / `ghost`。单独调提示词或处理一张图：

```bash
node scripts/illustrate.mjs prompt --role section --subject "a single stone lantern on a quiet path"
node scripts/illustrate.mjs process --in raw.png --out out/images/cover.png --mode duotone
```

选图原则：一张图只说一件事；不画具体人物面孔、可辨识品牌和文字；同一份 deck 用同一种画法；没有合适的图就留白。详见 [`references/illustration.md`](references/illustration.md)。

## 底纹、纹样与艺术字

- **底纹**：`balanced`（丝带 + 纹样，层次最丰富）与 `minimal`（只留框、纸、金线，适合数据密集或投影偏亮）。
- **纹样**：`meta.motifs` 里挑 1–2 个，透明度极低，按语义选：`circuit-chip` `neural-network` `sonar-rings` `gear-set` `sprout` `open-book` `mountain-sun` `wave-lines` `cloud-scroll` `bridge-arch` `city-skyline` `wind-turbine` `solar-panel-array` `wheat-ear` `ship-sail` `rocket-orbit` `torch-flame` `laurel-wreath` `compass-rose` `handshake-nodes`。没有合适的就不放。
- **艺术字**：只在 `cover` / `section` / `closing` 用（`"artTitle": true`），风格由 `meta.artTextStyle` 决定：`brush-red`（默认）、`brush-ink`、`brush-gold`、`cursive-red`、`rough-brush`、`display-serif`、`display-bold`、`serif-bold`。艺术字是图片，alt 文本与备注里保留标题原文；正文页标题保持原生文本，保证可编辑、可搜索。
- 单独渲染一张底板：

```bash
node scripts/make-background.mjs --preset balanced --motifs mountain-sun --out bg.png
```

不要改颜色和坐标，也不要叠额外色块、渐变、阴影。设计规范全文见 [`references/design.md`](references/design.md)。

## 自检 qa.mjs

只读 pptx，不改文件；有 error 时退出码为 1。

```bash
node scripts/qa.mjs out/deck.pptx --render out/qa    # 渲染每页 PNG + sheet.png 总表（需要 LibreOffice）
node scripts/qa.mjs out/deck.pptx --json report.json --max-warnings 20
```

| code | 级别 | 含义 |
|---|---|---|
| `pres.invalid` / `shape.off-canvas` | error | 结构问题 / 形状超出画布 |
| `text.overflow` | warn / error | 文字超出文本框，大溢出为 error |
| `font.too-small` | error | 字号 < 9pt |
| `font.small` / `font.family` | warn | 字号 < 11pt / 用了非微软雅黑的字体 |
| `text.overlap` | warn | 两个文字框重叠 > 25%（组件的装饰性重叠可忽略） |
| `text.sample` | warn | 残留“示例”“配图占位”“Lorem”或与组件样例相同 |
| `shape.outside-safe` | warn | 越过安全区 |
| `picture.no-alt` | warn | 图片没有 alt |
| `slide.dense` | warn | 单页正文 > 450 字 |
| `slot.empty` | info | 组件槽位留空 |

`--strict-samples` 把残留占位文字升级为 error。每项的处理办法见 [`references/qa.md`](references/qa.md)。

## 命令参考

```bash
node scripts/build.mjs <content.json> [--out deck.pptx] [--images dir] [--strict] [--fit] [--report r.json]
node scripts/qa.mjs <deck.pptx> [--render dir] [--scale 0.7] [--strict-samples] [--json r.json] [--max-warnings n] [--tolerance px]
node scripts/qa.mjs --self-test
node scripts/make-background.mjs --preset balanced --motifs mountain-sun --out bg.png
node scripts/illustrate.mjs prompt --role section --subject "..."
node scripts/illustrate.mjs process --in a.png --out b.png --mode key-white
node scripts/prepare-components.mjs      # 重新生成组件库（约 50 秒，需自备源版式库）
node scripts/make-docs.mjs               # 重新生成 references/components.md
node scripts/test-assets.mjs             # 背景 / 艺术字 / 插图处理自检
```

也可以用 `npm run build -- my-content.json --out out/deck.pptx`、`npm run qa -- out/deck.pptx`、`npm run test-assets`。

## 排错

| 现象 | 原因 / 处理 |
|---|---|
| `LibreOffice not found` | 装 LibreOffice，或设 `RED_PPT_SOFFICE=/path/to/soffice`；只影响预览渲染，不影响出 pptx |
| `component-unknown` | 组件 id 写错，查 `references/components.md` |
| `slot-unknown` | 槽位编号写错，按目录里该组件的表格填 |
| `slot-over-length` / 文字溢出 | 缩短文案，或加 `--fit` 自动缩两档字号 |
| 插图没出现 | 文件名必须是 `<images 目录>/<id>.png`，且第二遍要带 `--images` |
| 视频没封面 | 缺少 ffmpeg |
| 页脚压在边框上 | 不要手改 y 坐标；页脚区是预留的 994–1036 底部边距 |
| 目录里有 `shape.outside-safe` | 个别组件（如 `c33`）的装饰弧形会压进页边距，渲染图里不进朱漆框即可接受 |

## 目录结构

```
red-ppt/
├── SKILL.md                  AI 助手入口
├── README.md                 本文件
├── LICENSE / NOTICE.md       MIT 协议 / 第三方素材声明
├── package.json              Node ≥ 22.18，ESM
├── references/               content-schema、components、design、illustration、qa、setup、CONTRACT
├── scripts/                  build / qa / make-background / illustrate / prepare-components / make-docs / test-assets
│   └── lib/                  各模块实现
├── assets/
│   ├── components/           components.pptx、manifest.json、previews/
│   ├── fonts/                10 个开源字体（约 72 MB）
│   ├── motifs/               20 个纹样 SVG + index.json
│   └── source/               原始版式库（不入库）
└── examples/                 content.example.json、example-sheet.png
```

仓库约 100 MB，其中字体 72 MB、组件预览 26 MB。只出 pptx 且不用艺术字时可删 `assets/fonts`；`assets/components/previews` 只作文档用途，可删。删除后 `test-assets.mjs` 会失败。

## 重新生成组件库

组件库由 `assets/source/layout-library.pptx` 程序化清洗而来（去掉原版标题、页脚、底色，统一配色与字体，缩放到内容区，重命名槽位）。该文件是第三方模板，授权未确认，**没有放进仓库**。需要重新生成时，自备一份 35 页版式库放到该路径：

```bash
node scripts/prepare-components.mjs
node scripts/make-docs.mjs
```

会覆盖 `assets/components/*` 与 `references/components.md`，操作前确保 git 干净。构建契约见 [`references/CONTRACT.md`](references/CONTRACT.md)。

## 协议与第三方素材

代码与文档以 [MIT](LICENSE) 协议发布。

以下内容**不在 MIT 范围内**，详见 [`NOTICE.md`](NOTICE.md)：

- `assets/fonts/`：10 个字体均为 SIL Open Font License 1.1。
- `assets/components/`：35 个组件由一份第三方 PowerPoint 模板清洗而来，其授权**未确认**。公开发布本仓库或商用前，请先向模板来源确认授权，或换成自有版式库后重新生成。
- npm 依赖：不入库，各自遵循自己的协议。
