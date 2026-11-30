#!/usr/bin/env node
/**
 * Asset self-test.
 *
 * Renders every generated asset family into /tmp/assets-test:
 *   - balanced + minimal backgrounds
 *   - every art-text style
 *   - square and round seals
 *   - prompt payloads for every illustration role
 *   - synthetic "generated" rasters run through every processIllustration mode
 * and composes a labelled contact sheet (sheet.png) for visual review.
 *
 * Any exception aborts with a non-zero exit code.
 */
import fs from 'node:fs';
import fsp from 'node:fs/promises';
import path from 'node:path';
import { Resvg } from '@resvg/resvg-js';
import sharp from 'sharp';
import { PALETTE, CANVAS, SAFE, FONT_FILES, MOTIFS_DIR } from './lib/palette.mjs';
import { renderBackground, listMotifs } from './lib/background.mjs';
import { renderArtText, renderSeal, STYLES } from './lib/arttext.mjs';
import { buildPrompt, processIllustration } from './lib/illustration.mjs';

const OUT = '/tmp/assets-test';
const SHEET_W = 1600;
const M = 40;

const log = (...args) => console.log(...args);
const ensure = async (p) => {
  await fsp.mkdir(p, { recursive: true });
  return p;
};

/* ------------------------------ helpers ------------------------------ */

function dataUri(buf) {
  return `data:image/png;base64,${buf.toString('base64')}`;
}

function esc(v) {
  return String(v).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

function fitBox(w, h, maxW, maxH) {
  const k = Math.min(maxW / w, maxH / h, 1);
  return { w: w * k, h: h * k };
}

class Sheet {
  constructor(width) {
    this.width = width;
    this.parts = [];
    this.y = 0;
  }

  title(text, sub) {
    this.parts.push(`<text x="${M}" y="${this.y + 46}" font-family="Noto Sans SC" font-weight="700" font-size="34" fill="${PALETTE.red700}">${esc(text)}</text>`);
    if (sub) this.parts.push(`<text x="${M}" y="${this.y + 72}" font-family="Noto Sans SC" font-size="17" fill="#6b6257">${esc(sub)}</text>`);
    this.y += sub ? 96 : 66;
  }

  heading(text, note) {
    this.y += 12;
    this.parts.push(`<line x1="${M}" y1="${this.y}" x2="${this.width - M}" y2="${this.y}" stroke="${PALETTE.gold}" stroke-opacity=".55" stroke-width="1"/>`);
    this.parts.push(`<text x="${M}" y="${this.y + 26}" font-family="Noto Sans SC" font-weight="700" font-size="19" fill="${PALETTE.navy}">${esc(text)}</text>`);
    if (note) this.parts.push(`<text x="${M + 18 * text.length + 26}" y="${this.y + 26}" font-family="Noto Sans SC" font-size="14" fill="#8a8072">${esc(note)}</text>`);
    this.y += 42;
  }

  image(buf, x, y, w, h) {
    this.parts.push(`<image href="${dataUri(buf)}" x="${x.toFixed(2)}" y="${y.toFixed(2)}" width="${w.toFixed(2)}" height="${h.toFixed(2)}" preserveAspectRatio="xMidYMid meet"/>`);
  }

  label(text, x, y, color = '#5d5449', size = 15) {
    this.parts.push(`<text x="${x}" y="${y}" font-family="Noto Sans SC" font-size="${size}" fill="${color}">${esc(text)}</text>`);
  }

  /**
   * One captioned tile. The image is centred inside a box; a checkerboard can
   * be drawn behind it so transparency is visible in the sheet.
   */
  tile(buf, iw, ih, x, y, boxW, boxH, caption, opts = {}) {
    const labelH = 24;
    if (opts.checker) this.parts.push(`<rect x="${x}" y="${y}" width="${boxW}" height="${boxH}" fill="url(#checker)" stroke="#d9d0bf" stroke-width="1"/>`);
    const box = fitBox(iw, ih, boxW, boxH);
    const bx = x + (boxW - box.w) / 2;
    const by = y + (boxH - box.h) / 2;
    this.image(buf, bx, by, box.w, box.h);
    this.label(caption, x, y + boxH + labelH - 4, opts.captionColor || '#5d5449', opts.captionSize || 15);
  }

  render() {
    return `<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink" width="${this.width}" height="${Math.ceil(this.y)}" viewBox="0 0 ${this.width} ${Math.ceil(this.y)}">
<defs>
  <pattern id="checker" width="24" height="24" patternUnits="userSpaceOnUse">
    <rect width="24" height="24" fill="#efe9dd"/><rect width="12" height="12" fill="#e3dacb"/><rect x="12" y="12" width="12" height="12" fill="#e3dacb"/>
  </pattern>
</defs>
<rect width="${this.width}" height="${Math.ceil(this.y)}" fill="#fcf9f3"/>
${this.parts.join('\n')}
</svg>`;
  }
}

function svgToPng(svg) {
  const resvg = new Resvg(svg, {
    font: { fontFiles: [...FONT_FILES], loadSystemFonts: false, defaultFontFamily: 'Noto Sans SC' },
    background: 'rgba(0,0,0,0)',
  });
  return resvg.render().asPng();
}

/* --------------------------- synthetic input --------------------------- */

async function makeCalligraphyInput(file) {
  const art = await renderArtText({ text: '山高水长', style: 'brush-ink', height: 260 });
  const width = 1200;
  const height = 640;
  await sharp({ create: { width, height, channels: 4, background: '#ffffff' } })
    .composite([{ input: art.png, left: Math.round((width - art.width) / 2), top: Math.round((height - art.height) / 2) }])
    .png()
    .toFile(file);
  return { width, height };
}

async function makeSceneInput(file) {
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="1000" height="1000" viewBox="0 0 1000 1000">
  <rect width="1000" height="1000" fill="#FFFFFF"/>
  <circle cx="500" cy="340" r="170" fill="${PALETTE.red600}"/>
  <circle cx="500" cy="340" r="64" fill="#FFFFFF"/>
  <path d="M120 760 L320 500 L470 700 L620 470 L880 760 Z" fill="${PALETTE.navy}"/>
  <path d="M180 800 L340 620 L520 800 Z" fill="${PALETTE.red700}"/>
  <path d="M540 800 L700 640 L860 800 Z" fill="${PALETTE.navy}"/>
  <path d="M120 820 H880" stroke="${PALETTE.gold}" stroke-width="10" stroke-linecap="round"/>
  <path d="M160 860 H520" stroke="${PALETTE.gold}" stroke-width="6" stroke-linecap="round"/>
  <path d="M600 860 H840" stroke="${PALETTE.gold}" stroke-width="6" stroke-linecap="round"/>
  <g fill="none" stroke="${PALETTE.gold}" stroke-width="5" stroke-linecap="round">
    <path d="M690 300 q26 -22 52 0 q26 22 52 0"/>
    <path d="M740 240 q20 -16 40 0 q20 16 40 0"/>
  </g>
</svg>`;
  await fsp.writeFile(file, svgToPng(svg));
  return { width: 1000, height: 1000 };
}

/* -------------------------------- main -------------------------------- */

async function main() {
  const t0 = Date.now();
  await ensure(OUT);
  const results = [];
  const record = (name, file, w, h) => {
    results.push({ name, file, width: w, height: h });
    log(`  ${name.padEnd(30)} ${String(w).padStart(5)}x${h}  ${file}`);
  };

  log(`output dir: ${OUT}`);
  log(`palette check: red=${PALETTE.red500} navy=${PALETTE.navy} paper=${PALETTE.ivory} frame=${CANVAS.frame} safe=${SAFE.left}/${SAFE.top}`);

  /* backgrounds */
  const motifs = listMotifs();
  log(`motifs available: ${motifs.length}${motifs.length ? ` (${motifs.map((m) => m.id).join(', ')})` : ''}`);
  const preferred = ['circuit-chip', 'sonar-rings', 'cloud-scroll', 'sprout', 'wave-lines', 'gear-set'];
  const available = new Set(motifs.map((m) => m.id));
  const svgIds = new Set(
    fs.existsSync(MOTIFS_DIR) ? fs.readdirSync(MOTIFS_DIR).filter((f) => f.endsWith('.svg')).map((f) => f.replace(/\.svg$/, '')) : [],
  );
  const pick = preferred.filter((id) => available.has(id) || svgIds.has(id)).slice(0, 2);
  if (!pick.length && svgIds.size) pick.push([...svgIds][0]);
  log(`motifs used in balanced plate: ${pick.join(', ') || '(none)'}`);

  await renderBackground({ preset: 'balanced', motifs: pick }, path.join(OUT, 'background-balanced.png'));
  record('background balanced', path.join(OUT, 'background-balanced.png'), 1920, 1080);

  await renderBackground({ preset: 'minimal' }, path.join(OUT, 'background-minimal.png'));
  record('background minimal', path.join(OUT, 'background-minimal.png'), 1920, 1080);

  await renderBackground({ preset: 'balanced', ribbonSide: 'left', motifs: [] }, path.join(OUT, 'background-left-ribbon.png'));
  record('background left ribbon', path.join(OUT, 'background-left-ribbon.png'), 1920, 1080);

  /* art text */
  const styles = Object.keys(STYLES);
  const artFiles = [];
  for (const style of styles) {
    const { png, width, height } = await renderArtText({ text: '示例标题 Title 2025', style, height: 150 });
    const file = path.join(OUT, `arttext-${style}.png`);
    await fsp.writeFile(file, png);
    artFiles.push({ style, file, png, width, height });
    record(`arttext ${style}`, file, width, height);
  }

  /* seals */
  const sealDefs = [
    { text: '示例', shape: 'square', size: 150 },
    { text: '甲乙丙丁', shape: 'square', size: 150 },
    { text: '丙午', shape: 'round', size: 150 },
  ];
  const seals = [];
  for (const def of sealDefs) {
    const { png, width, height } = await renderSeal(def);
    const file = path.join(OUT, `seal-${def.text}-${def.shape}.png`);
    await fsp.writeFile(file, png);
    seals.push({ ...def, png, width, height, file });
    record(`seal ${def.text}`, file, width, height);
  }

  /* prompts */
  const promptRoles = [
    { role: 'cover', subject: 'a lone cormorant fisherman on a reed boat under a red disc sun' },
    { role: 'section', subject: 'a circular emblem of layered mountain ridges inside a gold ring' },
    { role: 'highlight', subject: 'a small sprig of plum blossom' },
    { role: 'calligraphy', subject: '行稳致远' },
  ];
  const prompts = {};
  for (const p of promptRoles) prompts[p.role] = buildPrompt(p);
  await fsp.writeFile(path.join(OUT, 'prompts.json'), `${JSON.stringify(prompts, null, 2)}\n`);
  log(`  prompts.json written (${Object.keys(prompts).join(', ')})`);

  /* synthetic calligraphy -> modes */
  const calFile = path.join(OUT, 'input-calligraphy.png');
  const calDims = await makeCalligraphyInput(calFile);
  record('synthetic calligraphy', calFile, calDims.width, calDims.height);

  const inkModes = [
    { mode: 'ink', tint: PALETTE.red600 },
    { mode: 'key-white' },
    { mode: 'ghost', tint: PALETTE.navy },
  ];
  const calOut = [];
  for (const m of inkModes) {
    const out = path.join(OUT, `calligraphy-${m.mode}.png`);
    const r = await processIllustration({ input: calFile, output: out, mode: m.mode, tint: m.tint, fade: 0.12 });
    calOut.push({ ...m, ...r });
    record(`calligraphy ${m.mode}`, out, r.width, r.height);
  }

  /* synthetic colour scene -> modes */
  const sceneFile = path.join(OUT, 'input-scene.png');
  const sceneDims = await makeSceneInput(sceneFile);
  record('synthetic scene', sceneFile, sceneDims.width, sceneDims.height);

  const sceneModes = [
    { mode: 'key-white' },
    { mode: 'duotone', tint: PALETTE.red700 },
    { mode: 'ghost', tint: PALETTE.navy },
    { mode: 'ink', tint: PALETTE.navy },
  ];
  const sceneOut = [];
  for (const m of sceneModes) {
    const out = path.join(OUT, `scene-${m.mode}.png`);
    const r = await processIllustration({ input: sceneFile, output: out, mode: m.mode, tint: m.tint, fade: 0.12 });
    sceneOut.push({ ...m, ...r });
    record(`scene ${m.mode}`, out, r.width, r.height);
  }

  /* overlay compositing on the plate */
  const overlayBg = path.join(OUT, 'background-overlay.png');
  await renderBackground(
    {
      preset: 'minimal',
      overlays: [{ image: sceneOut[0].output, anchor: 'br', width: 460, opacity: 0.55, tint: PALETTE.navy }],
    },
    overlayBg,
  );
  record('background + overlay', overlayBg, 1920, 1080);

  /* spec.image passthrough */
  const copyOut = path.join(OUT, 'background-from-image.png');
  await renderBackground({ image: overlayBg }, copyOut, { width: 960 });
  const copyMeta = await sharp(copyOut).metadata();
  if (copyMeta.width !== 960) throw new Error(`spec.image resize failed: ${copyMeta.width}`);
  record('spec.image passthrough', copyOut, copyMeta.width, copyMeta.height);

  /* ---------------------------- contact sheet ---------------------------- */

  const sheet = new Sheet(SHEET_W);
  sheet.title(
    'asset self-test',
    `backgrounds · art text · seals · illustration prompts and keying · generated ${new Date().toISOString().slice(0, 19).replace('T', ' ')}`,
  );

  sheet.heading('Backgrounds', '1920x1080 · balanced (2 motifs) / minimal / left ribbon');
  {
    const colW = (SHEET_W - M * 2 - 24) / 2;
    const imgH = (colW * 9) / 16;
    const bgBal = fs.readFileSync(path.join(OUT, 'background-balanced.png'));
    const bgMin = fs.readFileSync(path.join(OUT, 'background-minimal.png'));
    const bgLeft = fs.readFileSync(path.join(OUT, 'background-left-ribbon.png'));
    const y = sheet.y;
    sheet.tile(bgBal, 1920, 1080, M, y, colW, imgH, `balanced — ${pick.join(', ') || 'no motifs'}`);
    sheet.tile(bgMin, 1920, 1080, M + colW + 24, y, colW, imgH, 'minimal — paper only');
    sheet.y = y + imgH + 30;
    const y2 = sheet.y;
    sheet.tile(bgLeft, 1920, 1080, M, y2, colW, imgH, 'balanced, ribbon on the left');
    sheet.y = y2 + imgH + 34;
  }

  sheet.heading('Art text', `style list: ${styles.join(' · ')}`);
  {
    const cols = 2;
    const gap = 24;
    const colW = (SHEET_W - M * 2 - gap) / cols;
    const cellH = 128;
    for (let i = 0; i < artFiles.length; i += 1) {
      const item = artFiles[i];
      const x = M + (i % cols) * (colW + gap);
      const y = sheet.y + Math.floor(i / cols) * (cellH + 42);
      sheet.tile(item.png, item.width, item.height, x, y, colW, cellH, `${item.style} — ${STYLES[item.style].description}`, {
        captionSize: 13,
      });
    }
    sheet.y += Math.ceil(artFiles.length / cols) * (cellH + 42) + 10;
  }

  sheet.heading('Seals', 'characters reversed out of the plate');
  {
    const y = sheet.y;
    const box = 190;
    seals.forEach((s, i) => {
      sheet.tile(s.png, s.width, s.height, M + i * (box + 40), y, box, box, `${s.text} (${s.shape})`);
    });
    sheet.y = y + box + 40;
  }

  sheet.heading('Illustration prompts', 'args for the generate_image tool (full JSON in prompts.json)');
  {
    const y = sheet.y;
    Object.entries(prompts).forEach(([role, p], i) => {
      const x = M + i * ((SHEET_W - M * 2) / 4);
      sheet.label(`${role}  ·  ${p.aspect_ratio}  ·  ${p.image_size}`, x, y + 16, PALETTE.red700, 16);
      const subject = p.subject.length > 46 ? `${p.subject.slice(0, 44)}…` : p.subject;
      sheet.label(subject, x, y + 38, '#5d5449', 13);
    });
    sheet.y = y + 66;
  }

  sheet.heading('Overlay compositing', 'generated illustration tinted and floated on the plate (right anchor)');
  {
    const y = sheet.y;
    const w = (SHEET_W - M * 2) * 0.62;
    const h = (w * 9) / 16;
    sheet.tile(fs.readFileSync(overlayBg), 1920, 1080, M, y, w, h, 'minimal plate + scene overlay at 55% navy tint');
    sheet.y = y + h + 34;
  }

  sheet.heading('Illustration keying', 'checkerboard = transparency · synthetic inputs run through every mode');
  {
    const cols = 4;
    const gap = 16;
    const boxW = (SHEET_W - M * 2 - gap * (cols - 1)) / cols;
    const boxH = 300;
    const tiles = [
      { buf: fs.readFileSync(calFile), w: calDims.width, h: calDims.height, caption: 'input: calligraphy on white' },
      ...calOut.map((o) => ({ buf: fs.readFileSync(o.output), w: o.width, h: o.height, caption: `calligraphy → ${o.mode}${o.tint ? ` ${o.tint}` : ''}` })),
    ];
    let y = sheet.y;
    tiles.forEach((t, i) => {
      const x = M + (i % cols) * (boxW + gap);
      if (i === cols) y += boxH + 44;
      sheet.tile(t.buf, t.w, t.h, x, y, boxW, boxH, t.caption, { checker: true, captionSize: 13 });
    });
    sheet.y = y + boxH + 48;

    const tiles2 = [
      { buf: fs.readFileSync(sceneFile), w: sceneDims.width, h: sceneDims.height, caption: 'input: colour scene on white' },
      ...sceneOut.map((o) => ({ buf: fs.readFileSync(o.output), w: o.width, h: o.height, caption: `scene → ${o.mode}${o.tint ? ` ${o.tint}` : ''}` })),
    ];
    y = sheet.y;
    tiles2.forEach((t, i) => {
      const x = M + (i % cols) * (boxW + gap);
      if (i === cols) y += boxH + 44;
      sheet.tile(t.buf, t.w, t.h, x, y, boxW, boxH, t.caption, { checker: true, captionSize: 13 });
    });
    sheet.y = y + boxH + 52;
  }

  const sheetSvg = sheet.render();
  await fsp.writeFile(path.join(OUT, 'sheet.svg'), sheetSvg);
  const sheetPng = svgToPng(sheetSvg);
  await fsp.writeFile(path.join(OUT, 'sheet.png'), sheetPng);
  record('contact sheet', path.join(OUT, 'sheet.png'), SHEET_W, Math.ceil(sheet.y));

  /* summary json for downstream tooling */
  await fsp.writeFile(path.join(OUT, 'manifest.json'), `${JSON.stringify({ generatedAt: new Date().toISOString(), outputs: results }, null, 2)}\n`);

  log(`\n${results.length} files, ${((Date.now() - t0) / 1000).toFixed(1)}s`);
}

main().catch((err) => {
  console.error(`test-assets: ${err && err.stack ? err.stack : err}`);
  process.exit(1);
});
