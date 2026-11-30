# 第三方素材声明

本仓库的**代码与文档**以 MIT 协议发布（见 `LICENSE`）。下列素材不是本项目原创，MIT 协议**不覆盖**它们，按各自条款使用。

## 1. 字体（`assets/fonts/`）——SIL Open Font License 1.1

授权文本：<https://openfontlicense.org>。以下版权行取自字体文件内嵌的 name 表。

| 文件 | 版权 |
|---|---|
| `NotoSansSC-Regular.otf` / `NotoSansSC-Bold.otf` | © 2014-2021 Adobe (http://www.adobe.com/) |
| `NotoSerifSC-Regular.otf` / `NotoSerifSC-Bold.otf` | © 2017-2024 Adobe (http://www.adobe.com/) |
| `MaShanZheng-Regular.ttf` | Copyright 2018 The MaShanZheng Project Authors (https://github.com/googlefonts/mashanzheng) |
| `LongCang-Regular.ttf` | Copyright 2018 The LongCang Project Authors (https://github.com/googlefonts/longcang) |
| `LiuJianMaoCao-Regular.ttf` | Copyright 2018 The Liu Jian Mao Cao Project Authors (https://github.com/googlefonts/liujianmaocao) |
| `ZhiMangXing-Regular.ttf` | Copyright 2018 The ZhiMangXing Project Authors (https://github.com/googlefonts/zhimangxing) |
| `ZCOOLXiaoWei-Regular.ttf` | Copyright 2018 The ZCOOL XiaoWei Project Authors (https://github.com/googlefonts/xiaowei) |
| `ZCOOLQingKeHuangYou-Regular.ttf` | Copyright 2018 The ZCOOL QingKe HuangYou Project Authors (https://github.com/googlefonts/zcool-qingke-huangyou) |

OFL 允许随软件再分发，但字体不得单独出售，修改后的字体不得沿用原保留字体名。用本仓库生成的 pptx 只嵌入艺术字 PNG，不嵌入字体文件。

## 2. 版式组件库（`assets/components/`）——来源授权未确认

35 个版式组件由一份第三方 PowerPoint 模板（35 页「红蓝高级版式库」，文档属性标题「五大工作成果展示/上半年回顾」，作者 张 琳）程序化清洗而来：去掉标题、页脚与底色，统一配色与字体，重排槽位。原模板的授权条款**未能确认**。

- 原始文件 `assets/source/layout-library.pptx` 已通过 `.gitignore` 排除，不随仓库分发。
- 清洗后的 `components.pptx`、`manifest.json`、`previews/` 仍是该模板的衍生物，**不能视为 MIT**。
- 公开发布本仓库（GitHub 等）或商用前，请先向原作者或模板来源确认授权，或用自有版式库替换后重新生成：`node scripts/prepare-components.mjs`。

## 3. npm 依赖

依赖不入库，由 `npm install` 按 `package-lock.json` 安装，各自带有授权文件：`@office-kit/pptx`、`@office-kit/pptx-preview`、`sharp`、`@resvg/resvg-js`、`@hyzyla/pdfium`、`fflate`、`@xmldom/xmldom`。再分发打包产物前请核对它们的协议。

## 4. 纹样（`assets/motifs/`）

20 个线稿 SVG 在仓库内没有第三方署名或来源记录，按本项目原创随代码以 MIT 发布；未做独立来源核查，如有疑问请自行复核。
