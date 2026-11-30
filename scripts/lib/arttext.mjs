/**
 * Brush / display typography rendered to transparent PNGs, plus red seals.
 *
 * Text is laid out glyph by glyph with fontkit so the canvas hugs the ink
 * (tight padding is added for the drop shadow) and characters missing from a
 * brush face fall back to Noto Serif SC / Noto Sans SC automatically.
 */
import path from 'node:path';
import { openSync as openFont } from 'fontkit';
import { Resvg } from '@resvg/resvg-js';
import { PALETTE, FONTS_DIR, FONT_FILES } from './palette.mjs';

const FALLBACK_SERIF = 'NotoSerifSC-Regular.otf';
const FALLBACK_SANS = 'NotoSansSC-Regular.otf';

/**
 * Art-text styles. `shadows` are expressed in em units of the font size so the
 * shadow stays proportional at every size.
 */
export const STYLES = Object.freeze({
  'brush-red': {
    description: 'Brush calligraphy in lacquer red with a subtle gold offset shadow.',
    font: 'MaShanZheng-Regular.ttf',
    family: 'Ma Shan Zheng',
    weight: 400,
    color: PALETTE.red600,
    roughness: 1,
    pad: 0.2,
    shadows: [
      { color: PALETTE.gold, opacity: 0.36, dx: 0.05, dy: 0.06, blur: 0.02 },
      { color: PALETTE.red900, opacity: 0.22, dx: -0.01, dy: 0.014, blur: 0.006 },
    ],
  },
  'brush-ink': {
    description: 'Ink-brush calligraphy in deep navy, for quiet statement lines.',
    font: 'MaShanZheng-Regular.ttf',
    family: 'Ma Shan Zheng',
    weight: 400,
    color: PALETTE.navy,
    roughness: 1,
    pad: 0.18,
    shadows: [{ color: PALETTE.red900, opacity: 0.2, dx: 0.02, dy: 0.03, blur: 0.01 }],
  },
  'cursive-red': {
    description: 'Flowing cursive in red, lighter and more gestural than brush calligraphy.',
    font: 'ZhiMangXing-Regular.ttf',
    family: 'Zhi Mang Xing',
    weight: 400,
    color: PALETTE.red500,
    roughness: 0.5,
    pad: 0.16,
    shadows: [{ color: PALETTE.red900, opacity: 0.16, dx: 0.02, dy: 0.028, blur: 0.012 }],
  },
  'rough-brush': {
    description: 'Rough dry-brush strokes with a raw, hand-cut feel.',
    font: 'LongCang-Regular.ttf',
    family: 'Long Cang',
    weight: 400,
    color: PALETTE.red600,
    roughness: 1.4,
    pad: 0.16,
    shadows: [],
  },
  'display-serif': {
    description: 'Elegant serif display (ZCOOL XiaoWei) in navy for section titles.',
    font: 'ZCOOLXiaoWei-Regular.ttf',
    family: 'ZCOOL XiaoWei',
    weight: 400,
    color: PALETTE.navy,
    roughness: 0,
    pad: 0.1,
    shadows: [],
  },
  'display-bold': {
    description: 'Heavy condensed display (ZCOOL QingKe HuangYou) in deep red for numbers and hooks.',
    font: 'ZCOOLQingKeHuangYou-Regular.ttf',
    family: 'ZCOOL QingKe HuangYou',
    weight: 400,
    color: PALETTE.red700,
    roughness: 0,
    pad: 0.1,
    shadows: [],
  },
  'serif-bold': {
    description: 'Bold Noto Serif SC in navy: formal, highly legible headline face.',
    font: 'NotoSerifSC-Bold.otf',
    family: 'Noto Serif SC',
    weight: 700,
    color: PALETTE.navy,
    roughness: 0,
    pad: 0.1,
    shadows: [],
  },
  'brush-gold': {
    description: 'Brush calligraphy in antique gold with a dark red shadow for contrast.',
    font: 'MaShanZheng-Regular.ttf',
    family: 'Ma Shan Zheng',
    weight: 400,
    color: PALETTE.gold,
    roughness: 0.9,
    pad: 0.18,
    shadows: [{ color: PALETTE.red900, opacity: 0.42, dx: 0.03, dy: 0.035, blur: 0.012 }],
  },
});

/** style -> {file, family, weight} */
export const FONT_CATALOG = Object.freeze(
  Object.fromEntries(
    Object.entries(STYLES).map(([name, spec]) => [
      name,
      { file: path.join(FONTS_DIR, spec.font), family: spec.family, weight: spec.weight },
    ]),
  ),
);

const fontCache = new Map();

function loadFont(file) {
  const abs = file.includes(path.sep) ? file : path.join(FONTS_DIR, file);
  if (!fontCache.has(abs)) fontCache.set(abs, openFont(abs));
  return fontCache.get(abs);
}

/** Pick a face that actually contains the character. */
function pickFont(ch, primaryFile) {
  const cp = ch.codePointAt(0);
  const primary = loadFont(primaryFile);
  if (cp === undefined || primary.hasGlyphForCodePoint(cp)) return primary;
  for (const fallback of [FALLBACK_SERIF, FALLBACK_SANS]) {
    const font = loadFont(fallback);
    if (font.hasGlyphForCodePoint(cp)) return font;
  }
  return primary;
}

function fontName(font) {
  return font.familyName;
}

/**
 * Lay a single line out glyph by glyph.
 * @returns {{items:Array, ink:{minX,maxX,minY,maxY}, advance:number}}
 */
function shapeLine(text, primaryFile, size, letterSpacing) {
  const items = [];
  let pen = 0;
  let minX = Infinity;
  let maxX = -Infinity;
  let minY = Infinity;
  let maxY = -Infinity;

  let run = null;
  const flush = () => {
    if (!run) return;
    const layout = run.font.layout(run.text);
    const scale = size / run.font.unitsPerEm;
    for (let i = 0; i < layout.glyphs.length; i += 1) {
      const glyph = layout.glyphs[i];
      const pos = layout.positions[i] || { xAdvance: 0, xOffset: 0, yOffset: 0 };
      const ch = [...run.text][i];
      const gx = pen + (pos.xOffset || 0) * scale;
      const advance = ch === ' ' ? size * 0.34 : (pos.xAdvance || 0) * scale;
      const bbox = glyph.path && glyph.path.commands.length ? glyph.path.bbox : null;
      if (bbox && bbox.maxX > bbox.minX && bbox.maxY > bbox.minY) {
        const x0 = gx + bbox.minX * scale;
        const x1 = gx + bbox.maxX * scale;
        const y0 = -(bbox.maxY * scale);
        const y1 = -(bbox.minY * scale);
        minX = Math.min(minX, x0);
        maxX = Math.max(maxX, x1);
        minY = Math.min(minY, y0);
        maxY = Math.max(maxY, y1);
        items.push({ ch, x: gx, font: run.font });
      } else {
        items.push({ ch, x: gx, font: run.font });
      }
      pen += advance + letterSpacing;
    }
    run = null;
  };

  for (const ch of [...text]) {
    const font = pickFont(ch, primaryFile);
    if (!run || run.font !== font) {
      flush();
      run = { font, text: '' };
    }
    run.text += ch;
  }
  flush();

  if (!Number.isFinite(minX)) {
    minX = 0;
    maxX = Math.max(1, pen);
    minY = -size * 0.7;
    maxY = 0;
  }

  return { items, ink: { minX, maxX, minY, maxY }, advance: pen };
}

function esc(value) {
  return String(value).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

function textMarkup(lines, fill, opts) {
  const { size } = opts;
  const dx = opts.offsetX || 0;
  const dy = opts.offsetY || 0;
  const parts = [];
  for (const line of lines) {
    const tspans = line.items
      .map((item) => {
        if (item.ch === ' ' || item.ch === '\t') return '';
        return `<tspan x="${(item.x + line.offsetX + dx).toFixed(2)}" font-family="${esc(fontName(item.font))}" font-weight="${/bold/i.test(String(item.font.postscriptName)) ? 700 : 400}">${esc(item.ch)}</tspan>`;
      })
      .join('');
    parts.push(`<text y="${(line.baseline + dy).toFixed(2)}" fill="${fill}" font-size="${size.toFixed(2)}" xml:space="preserve">${tspans}</text>`);
  }
  return parts.join('');
}

/**
 * Render art text to a transparent PNG.
 * @param {object} args
 * @param {string} args.text text (may contain newlines)
 * @param {keyof STYLES} [args.style]
 * @param {number} [args.height] font size in px
 * @param {number} [args.maxWidth] shrink-to-fit width in px
 * @param {'left'|'center'|'right'} [args.align]
 * @param {number} [args.letterSpacing] extra tracking in px
 * @param {string} [args.color] fill override
 * @returns {Promise<{png:Buffer,width:number,height:number}>}
 */
export async function renderArtText({
  text,
  style = 'brush-red',
  height = 140,
  maxWidth = 1600,
  align = 'left',
  letterSpacing = 0,
  color,
} = {}) {
  if (typeof text !== 'string' || text.trim() === '') throw new Error('renderArtText: text is required');
  const spec = STYLES[style];
  if (!spec) throw new Error(`renderArtText: unknown style "${style}" (have ${Object.keys(STYLES).join(', ')})`);

  const fill = color || spec.color;
  const rawLines = text.replace(/\r\n?/g, '\n').split('\n');
  const ls = Number.isFinite(letterSpacing) ? letterSpacing : 0;
  const primary = path.join(FONTS_DIR, spec.font);

  let size = Math.max(12, Number(height) || 140);
  let shaped = rawLines.map((line) => shapeLine(line, primary, size, ls));
  let widest = Math.max(...shaped.map((l) => l.ink.maxX - l.ink.minX));
  if (maxWidth && widest > maxWidth) {
    size *= maxWidth / widest;
    shaped = rawLines.map((line) => shapeLine(line, primary, size, ls));
    widest = Math.max(...shaped.map((l) => l.ink.maxX - l.ink.minX));
  }

  const lineHeight = size * 1.3;
  const pad = Math.round(size * (spec.pad || 0.1)) + 8;

  let top = Infinity;
  let bottom = -Infinity;
  const placed = shaped.map((line, i) => {
    const baseline = i * lineHeight;
    top = Math.min(top, baseline + line.ink.minY);
    bottom = Math.max(bottom, baseline + line.ink.maxY);
    return { ...line, baseline };
  });

  const canvasW = Math.ceil(widest + pad * 2);
  const canvasH = Math.ceil(bottom - top + pad * 2);
  const baseOffsetY = pad - top;
  const alignMode = align === 'center' || align === 'right' ? align : 'left';

  const drawLines = placed.map((line) => {
    const w = line.ink.maxX - line.ink.minX;
    let offsetX = pad - line.ink.minX;
    if (alignMode === 'center') offsetX = pad + (widest - w) / 2 - line.ink.minX;
    else if (alignMode === 'right') offsetX = pad + (widest - w) - line.ink.minX;
    return { ...line, offsetX, baseline: line.baseline + baseOffsetY };
  });

  const ids = 'r';
  const defs = [];
  if (spec.roughness > 0) {
    const freq = (18 / size).toFixed(4);
    const disp = (size * 0.012 * spec.roughness).toFixed(2);
    defs.push(
      `<filter id="${ids}rough" x="-8%" y="-12%" width="116%" height="124%" color-interpolation-filters="sRGB">` +
        `<feTurbulence type="fractalNoise" baseFrequency="${freq}" numOctaves="2" seed="11" result="n"/>` +
        `<feDisplacementMap in="SourceGraphic" in2="n" scale="${disp}" xChannelSelector="R" yChannelSelector="G"/>` +
        `</filter>`,
    );
  }
  const shadowLayers = (spec.shadows || []).map((sh, i) => {
    const fid = `${ids}sh${i}`;
    const blur = Math.max(0.2, size * sh.blur);
    defs.push(`<filter id="${fid}" x="-15%" y="-15%" width="130%" height="130%"><feGaussianBlur stdDeviation="${blur.toFixed(2)}"/></filter>`);
    const markup = textMarkup(drawLines, sh.color, { size, offsetX: size * sh.dx, offsetY: size * sh.dy });
    return `<g opacity="${sh.opacity}" filter="url(#${fid})">${markup}</g>`;
  });

  const main = textMarkup(drawLines, fill, { size, offsetX: 0, offsetY: 0 });
  const roughAttr = spec.roughness > 0 ? ` filter="url(#${ids}rough)"` : '';

  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${canvasW}" height="${canvasH}" viewBox="0 0 ${canvasW} ${canvasH}">
<defs>${defs.join('')}</defs>
${shadowLayers.join('\n')}
<g${roughAttr}>${main}</g>
</svg>`;

  const resvg = new Resvg(svg, {
    font: { fontFiles: [...FONT_FILES], loadSystemFonts: false, defaultFontFamily: 'Noto Sans SC' },
    background: 'rgba(0,0,0,0)',
  });
  const png = resvg.render().asPng();
  return { png, width: canvasW, height: canvasH };
}

/* ------------------------------------------------------------------ */
/* Seal stamp                                                          */
/* ------------------------------------------------------------------ */

function mulberry32(seed) {
  let a = seed >>> 0;
  return () => {
    a = (a + 0x6d2b79f5) >>> 0;
    let t = a;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

function hashText(text) {
  let h = 2166136261;
  for (const ch of text) {
    h ^= ch.codePointAt(0);
    h = Math.imul(h, 16777619);
  }
  return h >>> 0;
}

function glyphCenter(ch, font, fontSize) {
  const cp = ch.codePointAt(0);
  const useFont = cp !== undefined && font.hasGlyphForCodePoint(cp) ? font : loadFont(FALLBACK_SERIF);
  const layout = useFont.layout(ch);
  const scale = fontSize / useFont.unitsPerEm;
  const glyph = layout.glyphs[0];
    if (!glyph || !glyph.path || !glyph.path.commands.length) {
    return { font: useFont, dx: 0, dy: fontSize * 0.35 };
  }
  const b = glyph.path.bbox;
  const cx = ((b.minX + b.maxX) / 2) * scale;
  const cy = ((b.minY + b.maxY) / 2) * scale;
  return { font: useFont, dx: cx, dy: cy };
}

/**
 * Red seal stamp with characters reversed out of the plate.
 * @param {object} args
 * @param {string} args.text 1-4 characters
 * @param {number} [args.size]
 * @param {'square'|'round'} [args.shape]
 * @param {string} [args.color]
 * @returns {Promise<{png:Buffer,width:number,height:number}>}
 */
export async function renderSeal({ text, size = 120, shape = 'square', color } = {}) {
  const chars = [...String(text || '').replace(/\s+/g, '')].slice(0, 4);
  if (!chars.length) throw new Error('renderSeal: text is required');
  const s = Math.max(24, Math.round(Number(size) || 120));
  const plate = color || PALETTE.red500;
  const paper = PALETTE.ivory;
  const rnd = mulberry32(hashText(chars.join('')));
  const margin = s * 0.04;
  const box = s - margin * 2;
  const radius = shape === 'round' ? box / 2 : box * 0.07;
  const cx = s / 2;
  const cy = s / 2;
  const serif = loadFont(FALLBACK_SERIF);

  const cells = (() => {
    if (chars.length === 1) return [{ ch: chars[0], x: cx, y: cy, fs: box * 0.62 }];
    if (chars.length === 2) {
      return [
        { ch: chars[0], x: cx, y: cy - box * 0.22, fs: box * 0.36 },
        { ch: chars[1], x: cx, y: cy + box * 0.22, fs: box * 0.36 },
      ];
    }
    if (chars.length === 3) {
      const fs = box * 0.26;
      return [
        { ch: chars[0], x: cx, y: cy - box * 0.27, fs },
        { ch: chars[1], x: cx, y: cy, fs },
        { ch: chars[2], x: cx, y: cy + box * 0.27, fs },
      ];
    }
    const fs = box * 0.3;
    return [
      { ch: chars[0], x: cx - box * 0.2, y: cy - box * 0.2, fs },
      { ch: chars[1], x: cx + box * 0.2, y: cy - box * 0.2, fs },
      { ch: chars[2], x: cx - box * 0.2, y: cy + box * 0.2, fs },
      { ch: chars[3], x: cx + box * 0.2, y: cy + box * 0.2, fs },
    ];
  })();

  const glyphs = cells
    .map((cell, i) => {
      const { font, dx, dy } = glyphCenter(cell.ch, serif, cell.fs);
      const jx = (rnd() - 0.5) * cell.fs * 0.04;
      const jy = (rnd() - 0.5) * cell.fs * 0.04;
      const rot = (rnd() - 0.5) * 1.6;
      const x = cell.x + jx - dx;
      const y = cell.y + jy + dy;
      return `<text x="${x.toFixed(2)}" y="${y.toFixed(2)}" font-family="${esc(font.familyName)}" font-weight="700" font-size="${cell.fs.toFixed(2)}" fill="${paper}" transform="rotate(${rot.toFixed(2)} ${x.toFixed(1)} ${y.toFixed(1)})">${esc(cell.ch)}</text>`;
    })
    .join('');

  // Deterministic wear: a handful of paper-coloured specks and edge nicks.
  const specks = [];
  for (let i = 0; i < 10; i += 1) {
    const r = (0.003 + rnd() * 0.006) * s;
    const x = margin + rnd() * box;
    const y = margin + rnd() * box;
    specks.push(`<circle cx="${x.toFixed(2)}" cy="${y.toFixed(2)}" r="${r.toFixed(2)}" fill="${paper}" opacity="${(0.16 + rnd() * 0.34).toFixed(2)}"/>`);
  }
  for (let i = 0; i < 3; i += 1) {
    const side = Math.floor(rnd() * 4);
    const t = margin + rnd() * box;
    const r = (0.008 + rnd() * 0.012) * s;
    const x = side === 0 ? margin + r * 0.4 : side === 1 ? s - margin - r * 0.4 : t;
    const y = side === 2 ? margin + r * 0.4 : side === 3 ? s - margin - r * 0.4 : t;
    specks.push(`<circle cx="${x.toFixed(2)}" cy="${y.toFixed(2)}" r="${r.toFixed(2)}" fill="${paper}" opacity="${(0.5 + rnd() * 0.3).toFixed(2)}"/>`);
  }

  const strokeW = Math.max(0.8, s * 0.011).toFixed(2);
  const innerBorder =
    shape === 'round'
      ? `<circle cx="${cx}" cy="${cy}" r="${(box * 0.445).toFixed(2)}" fill="none" stroke="${paper}" stroke-opacity=".85" stroke-width="${strokeW}"/>`
      : `<rect x="${margin + box * 0.055}" y="${margin + box * 0.055}" width="${box * 0.89}" height="${box * 0.89}" rx="${radius * 0.6}" ry="${radius * 0.6}" fill="none" stroke="${paper}" stroke-opacity=".85" stroke-width="${strokeW}"/>`;

  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${s}" height="${s}" viewBox="0 0 ${s} ${s}">
<defs>
  <filter id="sealRough" x="-10%" y="-10%" width="120%" height="120%"><feTurbulence type="fractalNoise" baseFrequency="${(3 / s).toFixed(4)}" numOctaves="3" seed="7" result="n"/><feDisplacementMap in="SourceGraphic" in2="n" scale="${(s * 0.012).toFixed(2)}" xChannelSelector="R" yChannelSelector="G"/></filter>
</defs>
<g filter="url(#sealRough)">
  <rect x="${margin}" y="${margin}" width="${box}" height="${box}" rx="${radius}" ry="${radius}" fill="${plate}"/>
  ${innerBorder}
  ${glyphs}
  ${specks.join('')}
</g>
</svg>`;

  const resvg = new Resvg(svg, {
    font: { fontFiles: [...FONT_FILES], loadSystemFonts: false, defaultFontFamily: 'Noto Sans SC' },
    background: 'rgba(0,0,0,0)',
  });
  const png = resvg.render().asPng();
  return { png, width: s, height: s };
}
