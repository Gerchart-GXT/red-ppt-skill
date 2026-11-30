# 环境与资产

## 依赖

| 依赖 | 版本 | 用途 |
|---|---|---|
| Node | ≥ 22.18（已在 24.x 验证） | 所有脚本 |
| `@office-kit/pptx` | 0.28.0 | 读写 pptx |
| `@office-kit/pptx-preview` | 0.21.0 | 文字排版审计（溢出/换行测量） |
| `sharp` | ^0.34 | 位图处理（背景、抠底、缩略图） |
| `@resvg/resvg-js` | ^2.6.2 | 纹样 SVG 渲染 |
| `@hyzyla/pdfium` | ^3.0 | PDF → PNG（预览渲染，无需 poppler） |
| `fflate` / `@xmldom/xmldom` | — | pptx zip 与 XML 处理 |
| LibreOffice | 任意较新版本 | 仅 `qa.mjs --render` 需要 |
| ffmpeg | 任意较新版本 | 仅 `video` 字段抽首帧需要 |

```bash
cd red-ppt          # 本仓库根目录
npm install
node scripts/test-assets.mjs    # 自检：背景 / 艺术字 / 插图处理
node scripts/qa.mjs --self-test # 自检：QA 检查项
```

LibreOffice 探测顺序：`$RED_PPT_SOFFICE` → PATH 里的 `soffice`/`libreoffice` → `~/opt/lo/opt/*/program/soffice`。

```bash
export RED_PPT_SOFFICE=/usr/lib/libreoffice/program/soffice
```

## 目录

```
red-ppt/
├── SKILL.md                    Skill 入口（给 AI 助手读）
├── README.md                   给人读的完整说明
├── LICENSE / NOTICE.md         MIT 协议与第三方素材声明
├── references/                 文档（格式、设计、组件目录、配图、自检）
├── scripts/
│   ├── build.mjs               content.json → pptx（主命令）
│   ├── qa.mjs                  检查 + 渲染缩略图
│   ├── prepare-components.mjs  源版式库 → 组件库（35 页）
│   ├── make-docs.mjs           组件清单 → references/components.md
│   ├── make-background.mjs     单独渲染背景板
│   ├── illustrate.mjs          生图提示词 / 图片后期处理
│   ├── test-assets.mjs         资产自检
│   └── lib/                    实现（palette, background, arttext, illustration,
│                               components-prep, build-core, layouts, qa-checks, render）
├── assets/
│   ├── source/layout-library.pptx   原始 35 页版式库（不入库，见下；仅用于重新生成组件）
│   ├── components/components.pptx   清洗后的组件库（构建时导入）
│   ├── components/manifest.json     槽位表
│   ├── components/previews/         35 张预览 + 总表
│   ├── fonts/                       开源中文字体（艺术字渲染用）
│   └── motifs/                      20 个淡纹样 SVG + index.json
└── examples/content.example.json    可直接构建的示例内容
```

## 资产体积

- `assets/fonts` 约 72 MB（思源黑/宋 4 个 OTF + 6 个开源手写/装饰体）。只在生成艺术字和渲染预览时用；不用艺术字可以删掉，但 `test-assets.mjs` 会失败。
- `assets/components/previews` 约 26 MB（35 张 1600×900 PNG）。纯文档用途，可删。
- `node_modules` 约 62 MB，`npm install` 重建，不入库。

## 重新生成组件库

组件库是从 `assets/source/layout-library.pptx` 程序化清洗出来的（去掉原版标题/页脚/底色，统一配色与字体，缩放到内容区，重命名槽位）。约 50 秒：

```bash
node scripts/prepare-components.mjs
node scripts/make-docs.mjs
```

会覆盖 `assets/components/*` 与 `references/components.md`。改动前确保 git 干净。

`assets/source/layout-library.pptx` 是第三方模板，授权未确认，**不随仓库分发**（见 `.gitignore` 与 `NOTICE.md`）。要重新生成组件库，需自备一份结构相同的 35 页版式库放到该路径。日常出稿只用已清洗的 `components.pptx`，不需要它。

## 字体授权

`assets/fonts/` 内字体均为 SIL Open Font License 1.1（已核对字体文件内嵌的授权字段）：Noto Sans/Serif SC、站酷小薇/庆科黄油、马善政、龙藏、刘建毛草、志莽行。逐项版权见 `NOTICE.md`。艺术字以 PNG 形式嵌入 pptx，不随文件分发字体；正文只引用"微软雅黑"字体名。

## 作为 Skill 安装

AI 助手按目录名注册 Skill。把本仓库放到助手的 Skill 目录并命名为 `red-ppt`，例如：

```bash
git clone <本仓库地址> ~/.omp/agent/skills/red-ppt
cd ~/.omp/agent/skills/red-ppt && npm install
```

重启会话后 `skill://red-ppt` 可读。不用 AI 助手时，直接把它当普通 Node 项目使用即可。
