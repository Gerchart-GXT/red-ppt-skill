# 自检（qa.mjs）

出稿前必跑。它只读 pptx，不改文件；有 error 退出码为 1。

```bash
node scripts/qa.mjs out/deck.pptx --render out/qa
```

```
out/qa/slide-01.png … slide-NN.png   每页渲染
out/qa/sheet.png                     带编号与问题标记的缩略图总表
```

`--render` 需要 LibreOffice（`scripts/lib/render.mjs` 自动找 `soffice`/`libreoffice`，或设 `RED_PPT_SOFFICE`）。不渲染也能检查，只是看不到图。

## 检查项

| code | 级别 | 含义 | 怎么改 |
|---|---|---|---|
| `pres.invalid` | error | pptx 结构问题（id 重复、关系断裂等） | 通常意味着构建器 bug，不要手改 xml |
| `shape.off-canvas` | error | 形状超出画布 | 同上 |
| `shape.outside-safe` | warn | 形状越过安全区（页脚带与满版底图豁免） | 组件装饰可接受；正文越界要缩 |
| `text.overflow` | warn/error | 文字超出文本框（>3px 起报，大溢出为 error） | 缩短文案或 `--fit` |
| `text.overlap` | warn | 两个文字框大面积重叠（IoU > 25%） | 组件本身的装饰性重叠可忽略；内容错位要查槽位 |
| `text.sample` | warn | 残留占位文字（`示例`/`配图占位`/`Lorem`…）或与组件样例相同 | 补内容 |
| `font.small` | warn | 字号 < 11pt | 组件已保证 ≥11pt，出现说明文案过长被压缩 |
| `font.too-small` | error | 字号 < 9pt | 必须改 |
| `font.family` | warn | 用了非微软雅黑的字体 | 组件已统一，出现说明导入异常 |
| `picture.no-alt` | warn | 图片没有 alt 文本 | 艺术字/插图构建时会自动写 |
| `slot.empty` | info | 组件槽位留空 | 可接受，确认是有意留白 |
| `slide.dense` | warn | 单页正文 > 450 字 | 拆页 |

## 参数

| 参数 | 作用 |
|---|---|
| `--render <dir>` | 渲染 PNG + 缩略图总表 |
| `--scale <n>` | 渲染倍率（默认 0.7，约 1344×756） |
| `--json <file>` | 完整报告落盘 |
| `--max-warnings <n>` | 告警超过 n 条即失败（CI 用） |
| `--strict-samples` | 残留占位文字升级为 error |
| `--tolerance <px>` | 溢出容忍像素（默认 3） |
| `--manifest <file>` | 指定组件清单做样例比对（默认自动找 `assets/components/manifest.json`） |
| `--self-test` | 构造一批"故意有问题"的 deck，验证每个检查都能触发 |

## 读报告

```
slide 10 · 2 warnings, 4 info
  warn  text.overlap  slot:s01 — overlaps "slot:s05" on 38% of its box
  info  slot.empty    slot:ch1 — component slot left empty
…
by code
  text.overlap  8 warn
QA: 0 errors, 19 warnings, 4 info on 14 slides — pass
```

先看 `by code` 的分布，再挑 error 逐条改。组件页的 `text.overlap` 多半是组件本身的"大字压在标签框上"设计，只要渲染图里没有真重叠就放过。

已知可接受的告警：个别组件（如 `c33-six-gap-list`）的装饰弧形会压进 110px 页边距，触发 `shape.outside-safe`；渲染图里它停在纸面内、不进朱漆框，属于设计意图。

## 交付前清单

1. `qa.mjs` → **0 error**。
2. 打开 `sheet.png` 逐页看：标题不压线、组件不出框、页脚不压边框、图片比例正常。
3. 全文搜索 `示例` / `配图占位`，确认为 0。
4. 抽查 3 页文字是否可编辑（点击文本框）。
5. 用 PowerPoint/WPS 打开一次，确认字体回退可接受（正文微软雅黑）。
