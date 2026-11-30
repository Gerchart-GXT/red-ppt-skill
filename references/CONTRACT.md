# red_ppt_skill — build contract (shared by all scripts)

Goal: a CONTENT-AGNOSTIC skill. Given a `content.json`, produce a 16:9 `.pptx` with a lacquer-red frame +
warm paper background, native editable text, 35 diagram components, art-text titles and illustration slots.
No theme-specific words/IP anywhere in code, assets, manifests or docs (grep for names of any specific
project/film/brand must return nothing). Sample text in components is generic ("示例标题" style) or removed.

Runtime: Node >= 22 ESM, deps already in `node_modules`: `@office-kit/pptx` (0.28.0), `@office-kit/pptx-preview`,
`@resvg/resvg-js`, `sharp`, `fflate`, `@xmldom/xmldom`, `@hyzyla/pdfium`. No python. Never use rasterised slides.
`import * as K from '@office-kit/pptx'` + `import { loadPresentationFile, savePresentationToFile } from '@office-kit/pptx/node'`.
Known office-kit quirks: `findShapesByName` does NOT recurse into groups (use `getAllShapes` / walk groups);
`getSlideShapes` is top-level only; `setChartSpec(chartObj, spec)` where `chartObj` comes from `getSlideCharts(slide)[i]`
(`{shape, spec}`); `importSlide(targetPres, sourceSlide, targetLayout)` works across decks incl. charts and images;
`compactPackage` removes unused layouts; `validatePresentation(pres)` must return `[]`.

## Canvas
Slide = 12 192 000 x 6 858 000 EMU (13.333in x 7.5in). Design space 1920x1080 px, 1 px = 6350 EMU (`px2emu` in
`scripts/lib/palette.mjs`). Lacquer frame 44 px. Content SAFE area (px): left 110, right 110, top 90, bottom 70
(footer rule y=994). Title zone: y 90..180. Component content box: x 110..1810, y 200..985 (1700 x 785 px).
Palette: see `scripts/lib/palette.mjs` (red500 #B51D25 … red900, gold #C9A227, ivory/paper #F7F2E8, navy #1F3A5F).

## Fonts inside the pptx
Body and headings: `Microsoft YaHei` (latin + east-asian typeface), headings bold. (QA render maps it to bundled Noto Sans SC via
fontconfig in `scripts/lib/render.mjs`.) Artistic titles are PNGs from `scripts/lib/arttext.mjs`. Min effective font size in
components: 11 pt, body text >= 12 pt wherever the source allows. Text colour on paper: ink `#2B2B2B` / navy `#1F3A5F` / red.

## Background
`scripts/lib/background.mjs: renderBackground(spec, out, {width})` produces the 1920x1080 plate (red frame, paper, gold line,
corners, optional ribbon + faint line-art motifs from `assets/motifs/`). Build renders one PNG per distinct (preset, motifs, ribbon)
combination and sets it as the slide/master background so the same media is shared. Slides never carry their own footer bar.

## Component library (`assets/components/`)
- `components.pptx`: 35 slides, one component per slide, each cleaned: NO own background fill, NO footer bar, NO title text / title rule
  (the title is added natively by the build in the title zone), no shape outside the slide canvas, everything fitted (uniform scale,
  text sizes scaled with it) into the component content box. Only `srgbClr` colours (no `schemeClr`, so it is theme independent).
  Fonts normalised to `Microsoft YaHei`. Shapes that carry replaceable text are renamed `slot:<key>` (also inside groups).
  Slides whose source geometry cannot be fitted generically are repaired by a curated step in `prepare-components.mjs` (`CURATED`, keyed by slug).
  Charts' data is replaceable via `setChartSpec`.
- `manifest.json`: `{ version, canvas, contentBox:{x,y,w,h,unit:'px'}, components:[ ... ] }`, component =
  `{ id:'c01-<slug>', name:'<中文名>', sourceIndex:1..35, pattern:'<funnel|cycle|matrix|timeline|pyramid|kpi-grid|…>',
     description, bestFor:[…], capacity:{…short human summary, e.g. "3 columns x (title+2 lines)"},
     preview:'previews/c01.png',
     slots:[ { key:'s01', type:'text', role:'heading|label|number|body|caption|unit', sample:'<original sample text>',
               maxChars:<int>, maxLines:<int>, box:{x,y,w,h}, fontPt:<n>, group:'<optional logical group id, e.g. item1>' },
             { key:'ch1', type:'chart', chartType:'column|bar|line|pie|doughnut', categories:<n>, series:<n>, sample:{categories:[...],series:[{name,values}]} } ],
     optional:[ slot keys that may be left empty without leaving a hole ] }`.
  Slot keys are stable `s01..sNN` in READING ORDER (top→bottom, left→right, by shape-box centre, rows of ±30 px treated as one row);
  `group` ties together slots that belong to one repeated item so an author can fill item by item.
- `previews/cNN.png` (1600x900, on the real background) + `previews/_sheet.png` contact sheet.

## content.json
```json
{
  "meta": { "title": "…", "author": "…", "date": "…", "background": "balanced|minimal", "motifs": ["circuit-chip"],
            "ribbonSide": "right|left|none", "artTextStyle": "brush-red", "images": "images" },
  "slides": [
    { "layout": "cover", "title": "…", "subtitle": "…", "presenter": "…", "date": "…", "artTitle": true,
      "illustration": { "id": "cover", "role": "cover", "subject": "what the picture shows" } },
    { "layout": "agenda", "title": "目录", "items": [ { "title": "…", "desc": "…" } ] },
    { "layout": "section", "number": "01", "title": "…", "subtitle": "…", "artTitle": true,
      "illustration": { "id": "sec1", "role": "section", "subject": "…" } },
    { "layout": "bullets", "title": "…", "lead": "optional one-line lead", "bullets": [ { "head": "…", "text": "…" } ] },
    { "layout": "highlight", "title": "…", "statement": "one big sentence", "points": ["…"] },
    { "layout": "image-text", "title": "…", "body": "…", "bullets": ["…"], "imageSide": "left|right",
      "illustration": { "id": "x", "role": "highlight", "subject": "…" } },
    { "layout": "component", "component": "c07-…", "title": "…", "slots": { "s01": "…", "ch1": { "categories": [], "series": [] } },
      "illustration": { … optional … }, "notes": "speaker notes" },
    { "layout": "closing", "title": "谢谢", "subtitle": "…" }
  ]
}
```
Every slide may carry `notes` (speaker notes) and `background`/`motifs` overrides. Native layouts cover: cover (with `points` and
`meta.logo`), agenda (3–7 items), section, bullets (2–6), highlight, image-text (photo | video | illustration in one media slot),
gallery (2–6 supplied images with year + caption), evidence (2–4 headline numbers over an optional wide original graphic), closing.
Supplied media: `photo {file, caption, card, alt}`, `video {file, caption, source, alt}` — embedded as-is (photos capped at 1800 px,
JPEG unless alpha; clips embedded once with a poster frame extracted by ffmpeg). Title zone is native text (never an image) unless `artTitle` (cover/section/closing only),
and then the PNG replaces the native title but the plain title is also written to the alt text and slide notes.
Unfilled non-optional slots: default = text cleared + warning; `--strict` = error. Text longer than `maxChars` = warning (and with
`--fit` the build shrinks font by ≤ 2 steps).

## Illustration slots (two-pass workflow)
Pass 1: `node scripts/build.mjs content.json --out out/deck.pptx` writes the deck with visible dashed placeholders named `img:<id>` and
also `out/images/manifest.json` + `out/images/PROMPTS.md`: for every illustration `{id, slide, role, aspect, size, subject, prompt,
file:'<id>.png', treatment}` (prompts via `buildPrompt` in `scripts/lib/illustration.mjs`). A human generates the images and drops
`out/images/<id>.png` (any size, white or transparent backdrop).
Pass 2: re-run the same build command with `--images out/images` (or `meta.images`): each present file is processed with
`processIllustration` (treatment per role: ink/key-white/duotone/ghost) and replaces its placeholder, aspect-fitted; missing files
keep the placeholder and are listed in the build report. Build is idempotent and deterministic.

## QA (`scripts/qa.mjs deck.pptx [--manifest …] [--render out/qa]`)
`validatePresentation` == [], every shape inside the canvas, no shape outside the safe area except the background,
`auditTextLayout` overflow list (with tolerance), overlapping text boxes, leftover sample text (compare with manifest `sample`),
leftover placeholder labels, font-size floor, missing alt text on pictures, then LibreOffice render → PNGs + labelled
contact sheet. Exit code non-zero on errors; warnings printed.
