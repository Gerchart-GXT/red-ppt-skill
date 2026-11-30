# 配图（两遍流程）

插图不是必须的。但封面、章节扉页、重点页放一张克制的手绘感插图，比堆色块高级得多。

工作方式是**两遍**：第一遍构建器在每页留出虚线占位框，同时输出生图清单；你把图片丢进目录；第二遍同一个命令把图片嵌进去。这样"写内容"和"生成图片"可以并行，也可以只用第一遍交稿。

## 第一遍

```bash
node scripts/build.mjs my-content.json --out out/deck.pptx
```

产出：

```
out/deck.pptx              占位版（虚线框 + "配图占位 · role"）
out/images/manifest.json   每张图的 id、页码、尺寸、角色、处理方式
out/images/PROMPTS.md      人读版：文件名、尺寸、完整提示词
```

## 生图

`PROMPTS.md` 里每张图都有：`file`（文件名）、`aspect`（比例）、`treatment`（后期处理）、`subject`（画什么），以及一段可直接用的英文提示词。

用任意生图工具生成，**存成 `out/images/<id>.png`**（jpg/webp 也认）。要点：

1. **白底或透明底**。提示词里已经要求纯白背景、无边框、无投影、无文字。白底图会被自动抠底。
2. **主体别顶边**。留出至少 8% 白边，抠底后才不会被裁。
3. **不要文字**。生图模型写的字几乎都是错的；标题用艺术字，不要生成在图里。
4. 尺寸按清单给的来（`1536x1024` 或 `1024x1024`），大一点更好，构建时会缩。

需要单独调提示词时：

```bash
node scripts/illustrate.mjs prompt --role section --subject "a single stone lantern on a quiet path" --mood "quiet, ceremonial"
```

输出的 JSON 可直接作为 `generate_image` 工具参数（`subject` / `style` / `composition` / `lighting` / `aspect_ratio` / `image_size`）。

## 第二遍

```bash
node scripts/build.mjs my-content.json --out out/deck.pptx --images out/images
```

构建器对每张存在的文件：

1. 按角色做后期处理（抠白底、上色、羽化边缘）；
2. 等比放进占位框，居中，不裁切主体；
3. 设置 alt 文本为 `subject`（无障碍与检索）。

缺失的文件保留占位框，并在构建报告里列出，不会让整份 deck 失败。

## 四种角色

| role | 用在哪 | 比例 | 默认处理 | 构图要点 |
|---|---|---|---|---|
| `cover` | 封面右侧 | 3:2 | `duotone` | 宽幅场景，主体偏右，左侧留白给标题 |
| `section` | 章节扉页右侧 | 1:1 | `key-white` | 单个居中意象，四周留白 |
| `highlight` | 重点页右下、图文页一侧 | 1:1 | `key-white` | 小尺寸也能看清的简笔插画 |
| `calligraphy` | 需要书法字时 | 1:1 | `ink` | 只要字，居中，占画面 2/3 |

## 四种后期处理

| mode | 效果 | 适合 |
|---|---|---|
| `key-white` | 抠掉白底，保留原色，边缘羽化 | 彩稿、单色稿贴到纸面 |
| `ink` | 抠底 + 单色化（默认墨蓝/朱红） | 线稿、水墨、书法 |
| `duotone` | 双色调映射到红/纸两色 | 封面大图，和底色最融合 |
| `ghost` | 极淡的水印效果 | 背景装饰、不想抢文字的图 |

命令行单独处理：

```bash
node scripts/illustrate.mjs process --in raw.png --out out/images/cover.png --mode duotone
```

## 选图原则

- 一张图只说一件事：一个意象，不要拼贴。
- 不画具体人物面孔、不画可辨识品牌、不画文字。
- 风格统一：同一份 deck 用同一种画法（水墨/木刻/线描），不要一半写实一半扁平。
- 宁缺勿滥：没有合适的图就留白，`highlight` 页不放图也成立。

## 封面与章节的默认位置

| layout | 占位框（设计 px） |
|---|---|
| `cover` | x 1010, y 196, 740×664 |
| `section` | x 1010, y 214, 740×744 |
| `image-text` | 一侧 690×744（`imageSide` 决定左右） |
| `highlight` | x 1340, y 214, 400×400 |
| `component` | x 1470, y 86, 340×94（标题带右侧的小图，慎用） |
