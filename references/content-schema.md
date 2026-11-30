# content.json 格式

`build.mjs` 只认这一个输入。所有坐标、字号、配色由构建器决定，作者只写内容。字段缺失即用默认值；写错类型会报 error，容量不合适报 warning。

## 顶层

```json
{
  "meta": { ... },
  "slides": [ { "layout": "cover", ... }, ... ]
}
```

`slides` 至少一页，按数组顺序出页。

## meta

| 字段 | 类型 | 默认 | 说明 |
|---|---|---|---|
| `title` | string | `Presentation` | 文档属性标题 |
| `author` | string | `''` | 作者；封面未写 `presenter` 时用作署名 |
| `date` | string | — | 文档属性与封面日期（封面可用页级 `date` 覆盖） |
| `subject` / `keywords` | string | `''` | 文档属性 |
| `background` | `balanced` \| `minimal` | `balanced` | 底纹密度：`balanced` 带纹样，`minimal` 最干净（仅在内置底板时生效） |
| `backgroundImage` | string | — | 自带底板图片（相对 content.json）。设置后整份 deck 用它作背景，忽略 `background`/`motifs`/`ribbonSide`；按 1920×1080 覆盖裁切 |
| `motifs` | string[] | `[]` | 淡纹样 id，见 [设计规范](design.md#纹样) |
| `ribbonSide` | `right` \| `left` \| `none` | `right` | 竖向丝带位置 |
| `artTextStyle` | string | `brush-red` | 书法标题风格，见 [艺术字](design.md#艺术字) |
| `footer` | string | — | 页脚文字（封面与结尾页不显示） |
| `images` | string | — | AI 插图目录（相对 content.json）；等价于 `--images` |
| `logo` | string | — | 标识图片路径（相对 content.json），画在封面左上与结尾页顶部 |
| `created` / `modified` | ISO string | `2000-01-01T00:00:00Z` | 固定时间戳，保证可复现 |

`background` 也可以写成对象：`{ "preset": "minimal", "motifs": ["mountain-sun"], "ribbonSide": "none" }`。

## 页级通用字段

| 字段 | 类型 | 说明 |
|---|---|---|
| `layout` | string | 必填，见下表 |
| `title` | string | 除 `component` 外必填 |
| `notes` | string | 演讲备注（写入 pptx notes） |
| `background` | string \| object | 覆盖本页底纹（对象里可写 `image`） |
| `backgroundImage` | string | 覆盖本页底板图片 |
| `motifs` | string[] | 覆盖本页纹样 |
| `ribbonSide` | string | 覆盖本页丝带 |
| `illustration` | object | AI 插图槽位，见下 |
| `photo` | object | 真实照片/示意图，见下 |
| `video` | object | 嵌入视频，见下 |
| `points` | array | 仅 `cover`：3 条要点（`{head,text}` 或字符串） |
| `artTitle` | boolean | 仅 `cover`/`section`/`closing`：标题用书法艺术字图片（alt 文本仍保留标题） |

## photo（真实素材）

```json
"photo": { "file": "素材/图1.jpg", "caption": "图源：…", "card": true, "alt": "…" }
```

| 字段 | 说明 |
|---|---|
| `file` | 必填，相对 content.json 的图片路径（png/jpg/webp） |
| `caption` | 署名/说明，画在图片下方（13pt 灰） |
| `card` | `true` 时给图片加一张纸白卡片 + 细边，适合白底示意图/截图 |
| `alt` | 无障碍文本，默认用 caption |

照片按比例缩放（不裁切），超过 1800px 会缩到 1800px；有透明通道存 PNG，否则存 JPEG。用于 `cover`、`image-text`、`evidence`、`gallery`。

## video（视频）

```json
"video": { "file": "素材/片段.mp4", "caption": "现场回应 · 2024-12-03（42 秒）",
           "source": "视频来源：…", "alt": "…" }
```

| 字段 | 说明 |
|---|---|
| `file` | 必填，MP4（H.264/AAC 最稳），嵌入到 pptx |
| `caption` | 视频标题行（15pt 红） |
| `source` | 来源行（13pt 灰） |

第一帧由 ffmpeg 抽取做封面（需要 ffmpeg）；播放方式为点击播放、保留原声。仅 `image-text` 布局绘制视频，其他布局会告警并忽略。同一文件多处引用只嵌入一次。

## illustration

```json
"illustration": { "id": "sec1", "role": "section", "subject": "a single stone lantern on a quiet path" }
```

| 字段 | 说明 |
|---|---|
| `id` | 必填，全局唯一；决定文件名 `<id>.png` |
| `role` | `cover` \| `section` \| `highlight` \| `calligraphy`，决定构图提示与后期处理 |
| `subject` | 画什么（英文效果最好）；不写则提示词退化为通用描述 |
| `mood` | 可选，情绪词，覆盖角色默认 |
| `treatment` | 可选，强制 `ink` \| `key-white` \| `duotone` \| `ghost` |

每页最多一个插图槽位；不同 layout 的槽位位置不同（封面右侧、章节页右侧、图文页一侧、highlight 右下小图）。

## 各 layout 字段

### cover
`title` `subtitle` `presenter` `date` `artTitle` `illustration` — 标题 44pt 起自动缩，副标题 26pt 起。

### agenda
`items[]`（3–7 条，超出仍渲染但会告警），每条 `{ "title": "...", "desc": "..." }`，`desc` 可省。

### section
`number`（如 `"01"`）`title` `subtitle` `artTitle` `illustration`。

### bullets
`lead`（可选一句导语）`bullets[]`（2–6 条），每条 `{ "head": "...", "text": "..." }` 或纯字符串；`head` 用红棕色加粗（日期、部门、阶段名），`text` 跟在同一行。`head` 8 字内、`text` 40 字内最稳。

### highlight
`statement`（必填，一句结论，30 字内最佳）`points[]`（0–4 条短句）`illustration`。

### image-text
`body`（段落）或 `bullets[]`（二选一必填；每条可为字符串或 `{head,text}`）`imageSide`（`left`/`right`，默认 `right` 即文左图右）。媒体位可以放 `photo`、`video` 或 `illustration`（三者取其一，按 photo → video → illustration 顺序）。

### gallery
```json
{ "layout": "gallery", "title": "五部作品", "lead": "一句导语（可选）",
  "items": [ { "image": "素材/a.jpg", "year": "1961／1964", "caption": "作品名　一句说明" } ],
  "note": "底部注释（可选）" }
```
2–6 项；`image` 必填（相对路径），`year` 22pt 红、`caption` 17pt 墨色。适合作品时间线、案例对照、照片墙。

### evidence
```json
{ "layout": "evidence", "title": "用原始报告看证据",
  "numbers": [ { "value": "2048", "unit": "块", "label": "训练集群规模" } ],
  "photo": { "file": "素材/表.png", "card": true, "caption": "表源：…" },
  "note": "口径说明（可选）" }
```
2–4 个大数字（58pt 起自动缩）+ 可选整幅原图（原表、截图、图表）+ 可选注释。数字与图片都可省略其一。

### component
```json
{
  "layout": "component",
  "component": "c13-five-step-cycle",
  "title": "五个环节的循环",
  "slots": { "s01": "调研", "s02": "先看清问题，再决定投入多少。" },
  "illustration": { "id": "x", "role": "highlight", "subject": "..." },
  "notes": "……"
}
```
`slots` 键为该组件的槽位号，值：文本槽位填 string；图表槽位填 `{ "categories": [...], "series": [{ "name": "...", "values": [...] }] }`。未填的非必填空槽会被清空并告警；`--strict` 时非 `optional` 槽位缺失即报错。

### closing
`title`（默认"谢谢"）`subtitle`。

## 校验与容错

| code | 级别 | 含义 |
|---|---|---|
| `layout-unknown` | error | layout 名不在清单里 |
| `title-missing` | error | 非组件页缺 title |
| `component-unknown` | error | 组件 id 不存在 |
| `illustration-duplicate` | error | 同一 id 用了两次 |
| `capacity` | warning | agenda/bullets 条数超出设计区间 |
| `slot-over-length` | warning | 槽位文字超过 `maxChars`（`--fit` 时先缩字号） |
| `slot-unknown` | warning | `slots` 里写了组件没有的键 |
| `motif-unknown` | warning | 纹样 id 没有对应 svg |
| `art-style` | warning | 书法风格名不认识 |

## 最小可用示例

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

组件页示例（槽位号查 `references/components.md` 中该组件的表格，`maxChars` 是硬约束）：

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

注意 `s07` 这类 `number` 槽位只放一个数字/序号，`s05` 这类 `label` 才是短句；角色与上限见目录表格。

`--strict` 要求组件页的每个非 `optional` 槽位都填满（适合"不能漏一格"的正式稿）；不加 `--strict` 时，空槽位被清空并逐条告警，成稿仍然可交付。文字超出 `maxChars` 时加 `--fit` 自动缩两档字号，仍超长则保留告警。

