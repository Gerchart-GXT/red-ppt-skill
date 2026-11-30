/**
 * Component-library preparation: turns a source layout deck into the cleaned,
 * content-agnostic component library described in references/CONTRACT.md.
 *
 * The pipeline runs in three stages:
 *
 *  1. `transformSlideXml()` — raw OOXML surgery per slide: drop the title text
 *     box / title rule / footer bar / slide background, clip bleed, resolve
 *     every scheme colour to sRGB (snapped to the red/navy/grey palette),
 *     normalise fonts to Microsoft YaHei, replace sample text with neutral
 *     placeholders, rename text carriers to `slot:sNN` / `slot:chN`, and fit
 *     the remaining content uniformly into the component content box
 *     (1700 x 785 px at 110,200). Scaling happens on top-level shape
 *     transforms only: a group child automatically inherits its group's
 *     scale, so its own geometry and font sizes stay in child space.
 *
 *  2. office-kit post-processing (see scripts/prepare-components.mjs):
 *     chart data replacement through `setChartSpec`, text-overflow fitting
 *     driven by `auditTextLayout`, deck neutralisation (one bare master,
 *     one bare layout), `compactPackage`, `validatePresentation`.
 *
 *  3. A final package sanitising pass that resolves any scheme colour the
 *     chart writer reintroduced, so the shipped file contains `srgbClr` only.
 */
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import { PALETTE } from './palette.mjs';

/* ------------------------------------------------------------------ canvas */

export const EMU_PER_PX = 6350;
export const CANVAS = Object.freeze({ w: 12192000, h: 6858000 });

/** Source region that survives: below the title rule, above the footer bar. */
export const CROP = Object.freeze({ x: 0, y: 723746, r: 12192000, b: 6657474 });

/** Component content box (px) that every cleaned slide is fitted into. */
export const CONTENT_BOX = Object.freeze({ x: 110, y: 200, w: 1700, h: 785 });

/** Minimum effective font size (pt) in the component library. */
export const MIN_FONT_PT = 11;

/** Largest uniform scale-up allowed when a slide is smaller than the box. */
const MAX_UPSCALE = 1.15;

/* ------------------------------------------------------- palette snapping */

/**
 * Colours the component library is allowed to contain: the shared palette
 * (scripts/lib/palette.mjs) plus a small, fixed ramp of tints derived from it
 * so that fills, card backgrounds and hairlines keep their light/dark
 * relationships after snapping.
 */
export const COMPONENT_PALETTE = Object.freeze({
  red500: PALETTE.red500,
  red600: PALETTE.red600,
  red700: PALETTE.red700,
  red800: PALETTE.red800,
  red900: PALETTE.red900,
  red950: PALETTE.red950,
  redTint1: '#E48C91',
  redTint2: '#F2C3C6',
  gold: PALETTE.gold,
  gold2: PALETTE.gold2,
  ivory: PALETTE.ivory,
  paperWarm: '#EDE6D8',
  navy: PALETTE.navy,
  navyMid: '#33506F',
  navyLight: '#5C7899',
  navyPale: '#A9BBCC',
  ink: '#2B2B2B',
  grey600: '#5A5A5A',
  grey400: '#8C8C8C',
  grey200: '#C9C4B8',
  white: '#FFFFFF',
});

const PALETTE_HEX = new Set(Object.values(COMPONENT_PALETTE));

/** ECMA-376 preset colours that actually appear in decks (fallback: mid grey). */
export const PRESET_COLORS = Object.freeze({
  black: '#000000', white: '#FFFFFF', red: '#FF0000', green: '#008000', blue: '#0000FF',
  yellow: '#FFFF00', gray: '#808080', grey: '#808080', darkGray: '#A9A9A9', darkGrey: '#A9A9A9',
  lightGray: '#D3D3D3', lightGrey: '#D3D3D3', silver: '#C0C0C0', maroon: '#800000',
  navy: '#000080', olive: '#808000', purple: '#800080', teal: '#008080', aqua: '#00FFFF',
  cyan: '#00FFFF', fuchsia: '#FF00FF', magenta: '#FF00FF', lime: '#00FF00', orange: '#FFA500',
  brown: '#A52A2A', pink: '#FFC0CB', gold: '#FFD700', lightBlue: '#ADD8E6', darkBlue: '#00008B',
  darkRed: '#8B0000', darkGreen: '#006400', ivory: '#FFFFF0', beige: '#F5F5DC',
  slateGray: '#708090', slateGrey: '#708090', dimGray: '#696969', dimGrey: '#696969',
  steelBlue: '#4682B4', royalBlue: '#4169E1', skyBlue: '#87CEEB', indigo: '#4B0082',
  violet: '#EE82EE', salmon: '#FA8072', coral: '#FF7F50', tomato: '#FF6347', khaki: '#F0E68C',
  wheat: '#F5DEB3', tan: '#D2B48C', plum: '#DDA0DD', orchid: '#DA70D6', turquoise: '#40E0D0',
});

/* -------------------------------------------------------------- xml utils */

export function parseXml(xml) {
  const errors = [];
  const doc = new DOMParser({
    onError: (level, message) => {
      if (level !== 'warning') errors.push(`${level}: ${message}`);
    },
  }).parseFromString(xml, 'text/xml');
  if (errors.length) throw new Error(`XML parse failed: ${errors[0]}`);
  return doc;
}

export function serializeXml(doc) {
  return new XMLSerializer().serializeToString(doc);
}

export function elementChildren(node) {
  const out = [];
  for (let c = node.firstChild; c; c = c.nextSibling) if (c.nodeType === 1) out.push(c);
  return out;
}

export function directChild(node, name) {
  for (const c of elementChildren(node)) if (c.nodeName === name) return c;
  return null;
}

export function descendants(node, name) {
  return [...node.getElementsByTagName(name)];
}

/** Depth-first list of every descendant element (document order). */
export function allElements(node) {
  const out = [];
  const walk = (n) => {
    for (const c of elementChildren(n)) {
      out.push(c);
      walk(c);
    }
  };
  walk(node);
  return out;
}

/* ----------------------------------------------------------- shape walking */

const SHAPE_TAGS = new Set(['p:sp', 'p:pic', 'p:grpSp', 'p:graphicFrame', 'p:cxnSp']);

/** The `<p:cNvPr>` that names a shape (never a nested group child's one). */
export function shapeNameNode(shape) {
  for (const c of elementChildren(shape)) {
    if (!/^p:nv/.test(c.nodeName)) continue;
    for (const g of elementChildren(c)) if (/p:cNvPr$/.test(g.nodeName)) return g;
  }
  return null;
}

export function shapeName(shape) {
  const n = shapeNameNode(shape);
  return n ? n.getAttribute('name') || '' : '';
}

export function renameShape(shape, name) {
  const n = shapeNameNode(shape);
  if (n) n.setAttribute('name', name);
}

/** `<a:xfrm>` of a shape (grpSp uses p:grpSpPr, graphicFrame uses p:xfrm). */
export function shapeXfrm(shape) {
  switch (shape.nodeName) {
    case 'p:grpSp': {
      const pr = directChild(shape, 'p:grpSpPr');
      return pr ? directChild(pr, 'a:xfrm') : null;
    }
    case 'p:graphicFrame':
      return directChild(shape, 'p:xfrm');
    default: {
      const pr = directChild(shape, 'p:spPr');
      return pr ? directChild(pr, 'a:xfrm') : null;
    }
  }
}

function num(node, attr, fallback = 0) {
  const raw = node && node.getAttribute(attr);
  if (raw === null || raw === undefined || raw === '') return fallback;
  const v = Number(raw);
  return Number.isFinite(v) ? v : fallback;
}

/** Raw local box of a shape ({x,y,w,h} in its parent's coordinate space). */
export function localBox(shape) {
  const xf = shapeXfrm(shape);
  if (!xf) return null;
  const off = directChild(xf, 'a:off');
  const ext = directChild(xf, 'a:ext');
  if (!off || !ext) return null;
  return {
    x: num(off, 'x'),
    y: num(off, 'y'),
    w: num(ext, 'cx'),
    h: num(ext, 'cy'),
    rot: num(xf, 'rot') / 60000,
    flipH: xf.getAttribute('flipH') === '1' || xf.getAttribute('flipH') === 'true',
    flipV: xf.getAttribute('flipV') === '1' || xf.getAttribute('flipV') === 'true',
  };
}

export function setLocalBox(shape, box) {
  const xf = shapeXfrm(shape);
  if (!xf) return;
  const off = directChild(xf, 'a:off');
  const ext = directChild(xf, 'a:ext');
  if (off) {
    off.setAttribute('x', String(Math.round(box.x)));
    off.setAttribute('y', String(Math.round(box.y)));
  }
  if (ext) {
    ext.setAttribute('cx', String(Math.round(box.w)));
    ext.setAttribute('cy', String(Math.round(box.h)));
  }
}

/** Group child-space origin / size, used to map the group's contents. */
export function groupChildBox(shape) {
  const xf = shapeXfrm(shape);
  if (!xf) return null;
  const off = directChild(xf, 'a:chOff');
  const ext = directChild(xf, 'a:chExt');
  if (!off || !ext) return null;
  return { x: num(off, 'x'), y: num(off, 'y'), w: num(ext, 'cx'), h: num(ext, 'cy') };
}

/**
 * Walk every shape in a slide, returning records with the affine mapping from
 * the shape's local coordinate space to slide space:
 *
 *   abs = local * scale + offset        (scale uniform per axis)
 *
 * Group scaling is preserved, so `scale > 1` means the shape sits inside an
 * enlarged group. Rotation is carried on the record but not folded into the
 * mapping (rotated shapes are bounded with their rotated AABB instead).
 */
export function walkShapes(slideDoc, { includeGroups = true } = {}) {
  const tree = slideDoc.getElementsByTagName('p:spTree')[0];
  if (!tree) return [];
  const out = [];
  const walk = (parent, ctx, depth, ancestors) => {
    for (const node of elementChildren(parent)) {
      if (!SHAPE_TAGS.has(node.nodeName)) continue;
      const box = localBox(node);
      const rec = {
        node,
        index: out.length,
        tag: node.nodeName,
        name: shapeName(node),
        box,
        scale: ctx.scale,
        offset: ctx.offset,
        depth,
        ancestors,
        abs: box
          ? {
              x: box.x * ctx.scale.x + ctx.offset.x,
              y: box.y * ctx.scale.y + ctx.offset.y,
              w: box.w * ctx.scale.x,
              h: box.h * ctx.scale.y,
              rot: box.rot,
              flipH: box.flipH,
              flipV: box.flipV,
            }
          : null,
      };
      if (node.nodeName !== 'p:grpSp' || includeGroups) out.push(rec);
      if (node.nodeName === 'p:grpSp') {
        const child = groupChildBox(node);
        if (!child || !child.w || !child.h || !box) {
          walk(node, ctx, depth + 1, [...ancestors, rec]);
          continue;
        }
        const s = { x: box.w / child.w, y: box.h / child.h };
        const next = {
          scale: { x: ctx.scale.x * s.x, y: ctx.scale.y * s.y },
          offset: {
            x: ctx.offset.x + ctx.scale.x * box.x - ctx.scale.x * s.x * child.x,
            y: ctx.offset.y + ctx.scale.y * box.y - ctx.scale.y * s.y * child.y,
          },
        };
        walk(node, next, depth + 1, [...ancestors, rec]);
      }
    }
  };
  walk(tree, { scale: { x: 1, y: 1 }, offset: { x: 0, y: 0 } }, 0, []);
  return out;
}

/** Axis-aligned bounding box of a (possibly rotated) rect. */
export function rotatedAabb(box) {
  if (!box) return null;
  if (!box.rot) return { x: box.x, y: box.y, w: box.w, h: box.h };
  const rad = (box.rot * Math.PI) / 180;
  const cos = Math.abs(Math.cos(rad));
  const sin = Math.abs(Math.sin(rad));
  const w = box.w * cos + box.h * sin;
  const h = box.w * sin + box.h * cos;
  const cx = box.x + box.w / 2;
  const cy = box.y + box.h / 2;
  return { x: cx - w / 2, y: cy - h / 2, w, h };
}

export function unionBox(list) {
  const boxes = list.filter(Boolean);
  if (!boxes.length) return null;
  let x0 = Infinity;
  let y0 = Infinity;
  let x1 = -Infinity;
  let y1 = -Infinity;
  for (const b of boxes) {
    x0 = Math.min(x0, b.x);
    y0 = Math.min(y0, b.y);
    x1 = Math.max(x1, b.x + b.w);
    y1 = Math.max(y1, b.y + b.h);
  }
  return { x: x0, y: y0, w: x1 - x0, h: y1 - y0 };
}

export function intersects(a, b) {
  return a.x < b.x + b.w && b.x < a.x + a.w && a.y < b.y + b.h && b.y < a.y + a.h;
}

/* ------------------------------------------------------------------ colour */

const clamp01 = (v) => Math.min(1, Math.max(0, v));

export function hexToRgb(hex) {
  const h = String(hex).replace('#', '').trim();
  return [
    parseInt(h.slice(0, 2), 16) || 0,
    parseInt(h.slice(2, 4), 16) || 0,
    parseInt(h.slice(4, 6), 16) || 0,
  ];
}

export function rgbToHex([r, g, b]) {
  const c = (v) => Math.round(clamp01(v / 255) * 255).toString(16).padStart(2, '0').toUpperCase();
  return `${c(r)}${c(g)}${c(b)}`;
}

function rgbToHsl([r, g, b]) {
  const rn = r / 255;
  const gn = g / 255;
  const bn = b / 255;
  const max = Math.max(rn, gn, bn);
  const min = Math.min(rn, gn, bn);
  const l = (max + min) / 2;
  if (max === min) return { h: 0, s: 0, l };
  const d = max - min;
  const s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
  let h;
  if (max === rn) h = ((gn - bn) / d + (gn < bn ? 6 : 0)) / 6;
  else if (max === gn) h = ((bn - rn) / d + 2) / 6;
  else h = ((rn - gn) / d + 4) / 6;
  return { h: h * 360, s, l };
}

function hslToRgb({ h, s, l }) {
  const hh = (((h % 360) + 360) % 360) / 360;
  if (s === 0) return [l * 255, l * 255, l * 255];
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
  const p = 2 * l - q;
  const hue = (t) => {
    let tt = t;
    if (tt < 0) tt += 1;
    if (tt > 1) tt -= 1;
    if (tt < 1 / 6) return p + (q - p) * 6 * tt;
    if (tt < 1 / 2) return q;
    if (tt < 2 / 3) return p + (q - p) * (2 / 3 - tt) * 6;
    return p;
  };
  return [hue(hh + 1 / 3) * 255, hue(hh) * 255, hue(hh - 1 / 3) * 255];
}

/**
 * Snap an arbitrary colour onto the component palette. Red hues follow the red
 * ramp, blue hues the navy ramp, near-neutrals the warm grey ramp; every other
 * hue (orange, green, purple …) is folded into gold or red so no off-brand hue
 * survives.
 */
export function snapColor(hex) {
  const upper = String(hex).toUpperCase();
  if (PALETTE_HEX.has(`#${upper}`)) return `#${upper}`;
  const rgb = hexToRgb(upper);
  let { h, s, l } = rgbToHsl(rgb);
  if (s < 0.16) {
    if (l >= 0.965) return COMPONENT_PALETTE.white;
    if (l >= 0.9) return COMPONENT_PALETTE.ivory;
    if (l >= 0.78) return COMPONENT_PALETTE.paperWarm;
    if (l >= 0.62) return COMPONENT_PALETTE.grey200;
    if (l >= 0.42) return COMPONENT_PALETTE.grey400;
    if (l >= 0.22) return COMPONENT_PALETTE.grey600;
    return COMPONENT_PALETTE.ink;
  }
  const red = h >= 330 || h <= 25;
  const blue = h >= 180 && h <= 265;
  if (red) {
    if (l >= 0.8) return COMPONENT_PALETTE.redTint2;
    if (l >= 0.63) return COMPONENT_PALETTE.redTint1;
    if (l >= 0.42) return COMPONENT_PALETTE.red500;
    if (l >= 0.31) return COMPONENT_PALETTE.red700;
    if (l >= 0.18) return COMPONENT_PALETTE.red800;
    return COMPONENT_PALETTE.red900;
  }
  if (blue) {
    if (l >= 0.82) return COMPONENT_PALETTE.navyPale;
    if (l >= 0.62) return COMPONENT_PALETTE.navyLight;
    if (l >= 0.4) return COMPONENT_PALETTE.navyMid;
    return COMPONENT_PALETTE.navy;
  }
  if (h > 25 && h < 70) {
    return l >= 0.6 ? COMPONENT_PALETTE.gold2 : COMPONENT_PALETTE.gold;
  }
  // green / purple / anything else: keep the deck warm and on-brand
  if (h > 70 && h < 160) return l >= 0.6 ? COMPONENT_PALETTE.gold2 : COMPONENT_PALETTE.gold;
  return l >= 0.6 ? COMPONENT_PALETTE.redTint1 : COMPONENT_PALETTE.red700;
}

/** Theme colour scheme of a theme part, keyed by scheme name (dk1, accent1, …). */
export function themeColors(themeXml) {
  const doc = parseXml(themeXml);
  const scheme = doc.getElementsByTagName('a:clrScheme')[0];
  const out = {};
  if (!scheme) return out;
  for (const slot of elementChildren(scheme)) {
    const name = slot.nodeName.replace('a:', '');
    const srgb = elementChildren(slot).find((c) => c.nodeName === 'a:srgbClr');
    const sys = elementChildren(slot).find((c) => c.nodeName === 'a:sysClr');
    if (srgb) out[name] = `#${srgb.getAttribute('val').toUpperCase()}`;
    else if (sys) out[name] = `#${(sys.getAttribute('lastClr') || '000000').toUpperCase()}`;
  }
  return out;
}

/** Slide colour map (p:clrMap) → concrete scheme slots. */
export function colorMapOf(masterXml) {
  const doc = parseXml(masterXml);
  const map = doc.getElementsByTagName('p:clrMap')[0];
  const out = {
    bg1: 'lt1', tx1: 'dk1', bg2: 'lt2', tx2: 'dk2',
    accent1: 'accent1', accent2: 'accent2', accent3: 'accent3',
    accent4: 'accent4', accent5: 'accent5', accent6: 'accent6',
    hlink: 'hlink', folHlink: 'folHlink',
  };
  if (map) {
    for (const name of Object.keys(out)) {
      const v = map.getAttribute(name);
      if (v) out[name] = v;
    }
  }
  return out;
}

/** Apply OOXML colour modifiers (lumMod/lumOff/shade/tint/satMod/hueOff …). */
export function applyColorModifiers(hex, modifiers) {
  let rgb = hexToRgb(hex);
  let hsl = rgbToHsl(rgb);
  for (const [name, value] of modifiers) {
    const v = value / 100000;
    switch (name) {
      case 'lumMod': hsl = { ...hsl, l: hsl.l * v }; break;
      case 'lumOff': hsl = { ...hsl, l: hsl.l + v }; break;
      case 'satMod': hsl = { ...hsl, s: hsl.s * v }; break;
      case 'satOff': hsl = { ...hsl, s: hsl.s + v }; break;
      case 'hueMod': hsl = { ...hsl, h: hsl.h * v }; break;
      case 'hueOff': hsl = { ...hsl, h: hsl.h + v * 60 }; break;
      case 'shade': rgb = rgb.map((c) => c * v); break;
      case 'tint': rgb = rgb.map((c) => c * v + 255 * (1 - v)); break;
      default: break;
    }
    hsl = { ...hsl, l: clamp01(hsl.l), s: clamp01(hsl.s) };
    if (name === 'shade' || name === 'tint') {
      hsl = rgbToHsl(rgb.map((c) => Math.min(255, Math.max(0, c))));
    }
  }
  if (rgb.some((c) => c < 0 || c > 255)) rgb = rgb.map((c) => Math.min(255, Math.max(0, c)));
  const finalRgb = hslToRgb(hsl);
  return rgbToHex(finalRgb);
}

const MODIFIER_SLOTS = new Set([
  'alpha', 'alphaMod', 'alphaOff', 'hue', 'hueMod', 'hueOff', 'lum', 'lumMod', 'lumOff',
  'sat', 'satMod', 'satOff', 'shade', 'tint', 'comp', 'inv', 'gray', 'gamma', 'invGamma',
  'red', 'redMod', 'redOff', 'green', 'greenMod', 'greenOff', 'blue', 'blueMod', 'blueOff',
  'preset',
]);

/**
 * Replace every `<a:schemeClr>` in a part with an `<a:srgbClr>` in the
 * component palette, honouring its modifiers and keeping `<a:alpha>`.
 * `<a:srgbClr>` values already in the part are snapped to the palette too.
 */
export function resolveColors(doc, { theme, clrMap }) {
  const resolveSlot = (val) => {
    if (val === 'phClr') return '#808080';
    const mapped = clrMap[val] || val;
    return theme[mapped] || theme[val] || '#808080';
  };
  let changed = 0;
  for (const node of allElements(doc.documentElement)) {
    const tag = node.nodeName;
    if (tag !== 'a:schemeClr' && tag !== 'a:srgbClr' && tag !== 'a:sysClr' && tag !== 'a:prstClr') continue;
    const base = tag === 'a:schemeClr'
      ? resolveSlot(node.getAttribute('val') || 'accent1')
      : tag === 'a:srgbClr'
        ? `#${(node.getAttribute('val') || '000000').toUpperCase()}`
        : tag === 'a:sysClr'
          ? `#${(node.getAttribute('lastClr') || '000000').toUpperCase()}`
          : PRESET_COLORS[node.getAttribute('val') || ''] || '#808080';
    const mods = [];
    const keep = [];
    for (const child of elementChildren(node)) {
      if (MODIFIER_SLOTS.has(child.nodeName.replace('a:', ''))) {
        mods.push([child.nodeName.replace('a:', ''), Number(child.getAttribute('val') || 100000)]);
      }
      if (child.nodeName === 'a:alpha') keep.push(child);
    }
    const effective = mods.length ? applyColorModifiers(base, mods) : base;
    const snapped = snapColor(effective);
    if (node.nodeName === 'a:srgbClr' && `#${node.getAttribute('val').toUpperCase()}` === snapped && keep.length === elementChildren(node).length) {
      continue;
    }
    const repl = doc.createElementNS(node.namespaceURI, 'a:srgbClr');
    repl.setAttribute('val', snapped.replace('#', ''));
    for (const alpha of keep) repl.appendChild(alpha.cloneNode(true));
    node.parentNode.replaceChild(repl, node);
    changed += 1;
  }
  return changed;
}

/* ------------------------------------------------------------------- fonts */

export const BODY_FONT = 'Microsoft YaHei';

const FONT_REF_TAGS = new Set(['a:latin', 'a:ea', 'a:cs', 'a:sym']);

/**
 * Force every typeface reference to Microsoft YaHei (latin + east-asian +
 * complex script) and drop the panose/charset hints of the original face.
 * Theme references (`+mj-ea`, `+mn-lt`) are replaced by the literal name too,
 * so the file does not depend on the theme's font scheme.
 */
export function normalizeFonts(doc) {
  let changed = 0;
  for (const node of allElements(doc.documentElement)) {
    if (FONT_REF_TAGS.has(node.nodeName) || node.nodeName === 'a:buFont') {
      if (node.getAttribute('typeface') !== BODY_FONT) {
        node.setAttribute('typeface', BODY_FONT);
        changed += 1;
      }
      for (const attr of ['panose', 'pitchFamily', 'charset']) {
        if (node.getAttribute(attr) !== null) node.removeAttribute(attr);
      }
    }
  }
  return changed;
}

/** Rewrite a theme part's major/minor fonts to the body font. */
export function normalizeThemeFonts(themeXml) {
  return themeXml
    .replace(/(<a:majorFont>[\s\S]*?<\/a:majorFont>)/, (block) =>
      block
        .replace(/<a:latin[^>]*\/>/, '<a:latin typeface="Microsoft YaHei"/>')
        .replace(/<a:ea[^>]*\/>/, '<a:ea typeface="Microsoft YaHei"/>')
        .replace(/<a:cs[^>]*\/>/, '<a:cs typeface="Microsoft YaHei"/>'))
    .replace(/(<a:minorFont>[\s\S]*?<\/a:minorFont>)/, (block) =>
      block
        .replace(/<a:latin[^>]*\/>/, '<a:latin typeface="Microsoft YaHei"/>')
        .replace(/<a:ea[^>]*\/>/, '<a:ea typeface="Microsoft YaHei"/>')
        .replace(/<a:cs[^>]*\/>/, '<a:cs typeface="Microsoft YaHei"/>'));
}

/* -------------------------------------------------------------- text utils */

const CJK = /[\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff]/;
/** Characters that read as units/labels and must survive genericisation. */
const KEEP_CJK = new Set('年月日号度万亿个次第期周天时分秒');

const SHORT_PHRASES = {
  1: ['文', '示', '项', '一', '二'],
  2: ['示例', '说明', '要点', '内容', '项目', '模块', '阶段', '指标', '数据', '名称', '标题'],
  3: ['示例项', '说明文', '要点一', '模块一', '阶段一', '指标一', '示例一'],
  4: ['示例标题', '示例内容', '要点说明', '阶段名称', '指标名称', '示例模块'],
  5: ['示例说明文', '要点说明文', '示例内容项', '阶段名称一'],
  6: ['示例说明文字', '示例内容说明', '要点说明文字', '示例指标名称'],
};
const LONG_BASE = '示例说明文字内容示例说明文字内容';

function cjkFiller(length, seed) {
  if (length <= 0) return '';
  if (length <= 6) {
    const pool = SHORT_PHRASES[length];
    return pool[Math.abs(seed) % pool.length];
  }
  let out = '';
  for (let i = 0; i < length; i += 1) out += LONG_BASE[i % LONG_BASE.length];
  return out;
}

const LATIN = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ';

/** Approximate width of a string in CJK em units. */
export function textWidthEm(text) {
  let w = 0;
  for (const ch of String(text)) {
    if (ch === '\n') continue;
    if (CJK.test(ch)) w += 1;
    else if (ch === ' ') w += 0.3;
    else if (/[A-Za-z0-9]/.test(ch)) w += 0.56;
    else w += 0.45;
  }
  return w;
}

/**
 * Turn business copy into a neutral placeholder of the same length class:
 * digits become 0 (keeping %, separators and unit characters), latin words
 * become ABC-style runs, Chinese runs become 示例说明文字-style filler.
 * `maxEm` caps the result length in CJK ems.
 */
export function genericText(original, { maxEm = Infinity, seed = 0 } = {}) {
  const src = String(original ?? '').replace(/\s+/g, ' ').trim();
  if (!src) return '';
  const tokens = src.match(/[A-Za-z]+|[0-9]+(?:[.,][0-9]+)*%?|[\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff]+|[\s\S]/g) || [];
  let out = '';
  let latinRun = 0;
  for (const token of tokens) {
    if (/^[A-Za-z]+$/.test(token)) {
      if (token.length === 1) out += token;
      else {
        let s = '';
        for (let i = 0; i < token.length; i += 1) s += LATIN[(latinRun + i) % 8];
        latinRun += 1;
        out += s;
      }
    } else if (/^[0-9]/.test(token)) {
      out += token.replace(/[0-9]/g, '0');
    } else if (CJK.test(token[0])) {
      let piece = '';
      for (const ch of token) {
        if (KEEP_CJK.has(ch) && piece.length === 0) piece += ch;
        else if (KEEP_CJK.has(ch)) piece += ch;
        else piece += '\u0000';
      }
      // fill the placeholder positions with filler characters
      const holes = (piece.match(/\u0000/g) || []).length;
      const fill = cjkFiller(holes, seed);
      let k = 0;
      let rebuilt = '';
      for (const ch of piece) {
        if (ch === '\u0000') {
          rebuilt += fill[k] ?? '文';
          k += 1;
        } else rebuilt += ch;
      }
      out += rebuilt;
    } else if (token === '\n') {
      out += '\n';
    } else {
      out += token;
    }
  }
  out = out.replace(/\s+/g, ' ').trim();
  if (textWidthEm(out) > maxEm) {
    let acc = '';
    for (const ch of out) {
      if (textWidthEm(acc + ch) > maxEm) break;
      acc += ch;
    }
    out = acc.replace(/[\s，,、：:；;·.。]+$/u, '').trim();
  }
  return out;
}

/** True for strings that are numbers / percentages / ranges. */
export function isNumericText(text) {
  const t = String(text).trim();
  return t.length > 0 && /^[\s0-9.,%+\-×xX/~≈<>≤≥:：]+$/.test(t) && /[0-9]/.test(t);
}

/* ------------------------------------------------------------- text bodies */

export function txBody(shape) {
  return directChild(shape, 'p:txBody');
}

/** Paragraph text (runs + fields, ignoring soft line breaks). */
export function paragraphText(p) {
  let s = '';
  for (const c of elementChildren(p)) {
    if (c.nodeName === 'a:r' || c.nodeName === 'a:fld') {
      const t = directChild(c, 'a:t');
      s += t ? t.textContent : '';
    } else if (c.nodeName === 'a:br') s += '\n';
  }
  return s;
}

export function shapeText(shape) {
  const body = txBody(shape);
  if (!body) return '';
  return descendants(body, 'a:p').map(paragraphText).join('\n');
}

/** First run format of every paragraph, in text order. */
export function firstRunFormat(p) {
  const r = elementChildren(p).find((c) => c.nodeName === 'a:r' || c.nodeName === 'a:fld');
  return r ? directChild(r, 'a:rPr') : null;
}

/** Effective font size (pt) of a paragraph, falling back to sibling defaults. */
export function paragraphFontPt(p, fallback = 12) {
  const own = firstRunFormat(p);
  const size = own && own.getAttribute('sz');
  if (size) return Number(size) / 100;
  const defRPr = directChild(p, 'a:pPr') ? directChild(directChild(p, 'a:pPr'), 'a:defRPr') : null;
  if (defRPr && defRPr.getAttribute('sz')) return Number(defRPr.getAttribute('sz')) / 100;
  const end = directChild(p, 'a:endParaRPr');
  if (end && end.getAttribute('sz')) return Number(end.getAttribute('sz')) / 100;
  const body = p.parentNode;
  const lst = body ? directChild(body, 'a:lstStyle') : null;
  if (lst) {
    const lvl = lst.getElementsByTagName('a:defRPr')[0];
    if (lvl && lvl.getAttribute('sz')) return Number(lvl.getAttribute('sz')) / 100;
  }
  return fallback;
}

/* ------------------------------------------------------- geometry transforms */

/**
 * Clip every shape that pokes outside `CROP` back into it. Shapes that vanish
 * are removed from the tree; groups are clipped through their children so the
 * design's bleed is cropped exactly like a viewport would.
 */
export function clipToCrop(slideDoc, { crop = CROP, onRemove = () => {} } = {}) {
  const records = walkShapes(slideDoc);
  const removed = [];
  const clipped = [];
  // Walk deepest-first so removing children does not invalidate parents.
  for (const rec of [...records].sort((a, b) => b.depth - a.depth)) {
    if (!rec.abs || !rec.box) continue;
    const aabb = rotatedAabb(rec.abs);
    if (rec.box.rot) continue; // leave rotated decorations untouched
    const inside = aabb.x >= crop.x - 1 && aabb.y >= crop.y - 1
      && aabb.x + aabb.w <= crop.r + 1 && aabb.y + aabb.h <= crop.b + 1;
    if (inside) continue;
    const nx = Math.max(aabb.x, crop.x);
    const ny = Math.max(aabb.y, crop.y);
    const nr = Math.min(aabb.x + aabb.w, crop.r);
    const nb = Math.min(aabb.y + aabb.h, crop.b);
    const w = nr - nx;
    const h = nb - ny;
    const areaRatio = (w * h) / Math.max(1, aabb.w * aabb.h);
    const keepW = w > 4000 && h > 4000;
    if (!keepW || areaRatio < 0.02) {
      // fully outside (or a hairline sliver): drop it
      rec.node.parentNode.removeChild(rec.node);
      removed.push(rec.name);
      onRemove(rec);
      continue;
    }
    // convert the clipped rect back into the shape's local space
    const local = {
      x: (nx - rec.offset.x) / rec.scale.x,
      y: (ny - rec.offset.y) / rec.scale.y,
      w: w / rec.scale.x,
      h: h / rec.scale.y,
    };
    const before = { ...rec.box };
    setLocalBox(rec.node, local);
    clipped.push({ name: rec.name, before, after: local });
  }
  return { removed, clipped };
}

/**
 * Uniformly scale + centre the slide content into the component content box.
 * Only top-level shape transforms are touched; group children inherit the
 * scale from their group (so their local geometry and font sizes stay valid).
 * Font sizes / stroke widths / shadow radii of top-level shapes are scaled by
 * the same factor so stored values stay physical.
 */
export function fitToContentBox(slideDoc, { crop = CROP, target = CONTENT_BOX } = {}) {
  const records = walkShapes(slideDoc, { includeGroups: false });
  const leaves = walkShapes(slideDoc);
  const boxes = [];
  for (const rec of leaves) {
    if (!rec.abs) continue;
    boxes.push(rotatedAabb(rec.abs));
  }
  const bb = unionBox(boxes);
  if (!bb) return null;
  const bbW = Math.max(1, bb.w);
  const bbH = Math.max(1, bb.h);
  const k = Math.min((target.w * EMU_PER_PX) / bbW, (target.h * EMU_PER_PX) / bbH, MAX_UPSCALE);
  const drawW = bbW * k;
  const drawH = bbH * k;
  const tx = target.x * EMU_PER_PX + ((target.w * EMU_PER_PX) - drawW) / 2 - bb.x * k;
  const ty = target.y * EMU_PER_PX + ((target.h * EMU_PER_PX) - drawH) / 2 - bb.y * k;

  const tree = slideDoc.getElementsByTagName('p:spTree')[0];
  for (const node of elementChildren(tree)) {
    if (!SHAPE_TAGS.has(node.nodeName)) continue;
    const box = localBox(node);
    if (!box) continue;
    setLocalBox(node, { x: box.x * k + tx, y: box.y * k + ty, w: box.w * k, h: box.h * k });
  }
  return { k, tx, ty, source: bb, drawn: { w: drawW, h: drawH } };
}

/**
 * Scale the *stored* font sizes, stroke widths and effect radii of every shape
 * that is NOT inside a group (children of groups are scaled by their group).
 * `scaleOf(rec)` gives the extra factor a shape's own values need.
 */
export function scaleShapeTypography(slideDoc, k, { minStrokeEmu = 6350 } = {}) {
  const records = walkShapes(slideDoc).filter((r) => r.depth === 0);
  for (const rec of records) {
    if (rec.tag === 'p:grpSp') continue;
    for (const tag of ['a:rPr', 'a:defRPr', 'a:endParaRPr']) {
      for (const node of descendants(rec.node, tag)) {
        const sz = node.getAttribute('sz');
        if (sz) node.setAttribute('sz', String(Math.max(100, Math.round(Number(sz) * k))));
        for (const spc of descendants(node, 'a:spcPts')) {
          const v = spc.getAttribute('val');
          if (v) spc.setAttribute('val', String(Math.max(100, Math.round(Number(v) * k))));
        }
      }
    }
    if (rec.tag === 'p:sp' || rec.tag === 'p:pic' || rec.tag === 'p:cxnSp') {
      for (const ln of descendants(rec.node, 'a:ln')) {
        const w = ln.getAttribute('w');
        if (w) ln.setAttribute('w', String(Math.max(minStrokeEmu, Math.round(Number(w) * k))));
      }
    }
    for (const eff of [...descendants(rec.node, 'a:outerShdw'), ...descendants(rec.node, 'a:glow'), ...descendants(rec.node, 'a:softEdge')]) {
      for (const attr of ['blurRad', 'dist', 'rad']) {
        const v = eff.getAttribute(attr);
        if (v) eff.setAttribute(attr, String(Math.round(Number(v) * k)));
      }
      for (const attr of ['sx', 'sy', 'kx', 'ky']) {
        const v = eff.getAttribute(attr);
        if (v) eff.setAttribute(attr, String(Math.round(Number(v) * k)));
      }
    }
  }
}

/* --------------------------------------------------------------- text edits */

function ensureTextRun(doc, p) {
  const runs = elementChildren(p).filter((c) => c.nodeName === 'a:r' || c.nodeName === 'a:fld');
  if (runs.length === 0) return null;
  // keep the first run only; drop the rest (and stray breaks)
  for (const extra of runs.slice(1)) p.removeChild(extra);
  const first = runs[0];
  if (first.nodeName === 'a:fld') {
    const r = doc.createElementNS(first.namespaceURI, 'a:r');
    const rPr = directChild(first, 'a:rPr');
    if (rPr) r.appendChild(rPr.cloneNode(true));
    const t = doc.createElementNS(first.namespaceURI, 'a:t');
    r.appendChild(t);
    p.replaceChild(r, first);
    return t;
  }
  let t = directChild(first, 'a:t');
  if (!t) {
    t = doc.createElementNS(first.namespaceURI, 'a:t');
    first.appendChild(t);
  }
  return t;
}

/**
 * Replace a shape's visible text with generic placeholders. Multi-run
 * paragraphs collapse onto their first run's format (documented in the
 * manifest: the slot's format is the first run's).
 */
export function replaceTextWithPlaceholders(doc, shape, { maxEm = Infinity, charsPerLine = Infinity, maxLines = Infinity, seed = 0 } = {}) {
  const body = txBody(shape);
  if (!body) return [];
  const paras = descendants(body, 'a:p');
  const originals = paras.map(paragraphText);
  let nonEmpty = Math.max(1, originals.filter((s) => s.trim()).length);
  // Never keep more paragraphs than the box can hold: extra lines are dropped.
  if (maxLines !== Infinity && nonEmpty > maxLines) {
    let kept = 0;
    paras.forEach((p, index) => {
      if (!originals[index].trim()) return;
      kept += 1;
      if (kept > maxLines) p.parentNode.removeChild(p);
    });
    nonEmpty = maxLines;
  }
  const perPara = Math.max(1, Math.min(charsPerLine, maxEm / nonEmpty));
  const out = [];
  paras.forEach((p, index) => {
    if (!p.parentNode) return;
    const original = originals[index];
    if (!original.trim()) {
      out.push('');
      return;
    }
    const slot = ensureTextRun(doc, p);
    if (!slot) {
      out.push('');
      return;
    }
    const text = genericText(original, { maxEm: perPara, seed: seed + index });
    slot.textContent = text;
    if (/^\s|\s$/.test(text)) slot.setAttribute('xml:space', 'preserve');
    out.push(text);
  });
  return out;
}

/** Set the text of one paragraph of a shape (index-based), keeping formats. */
export function setParagraphTexts(doc, shape, texts) {
  const body = txBody(shape);
  if (!body) return;
  const paras = descendants(body, 'a:p');
  paras.forEach((p, i) => {
    if (texts[i] === undefined) return;
    const t = ensureTextRun(doc, p);
    if (t) t.textContent = texts[i];
  });
}

/* ----------------------------------------------------------- font waterfall */

/** Every effective font size (pt) of a shape, scaled by its group context. */
export function shapeFontSizes(shape, scale = 1) {
  const body = txBody(shape);
  if (!body) return [];
  return descendants(body, 'a:p').map((p) => paragraphFontPt(p, 12) * scale);
}

/**
 * Raise every font smaller than MIN_FONT_PT to the floor. `scale` is the shape's
 * local→slide scale (1 for top-level shapes, group ratio for group children).
 * `ptBudget` lets the caller cap a specific slot (unused sizes pass through).
 */
export function enforceFontFloor(shape, scale = 1, minPt = MIN_FONT_PT) {
  const body = txBody(shape);
  if (!body) return 0;
  let raised = 0;
  const minStored = Math.ceil((minPt / scale) * 100 - 0.001);
  for (const tag of ['a:rPr', 'a:defRPr', 'a:endParaRPr']) {
    for (const node of descendants(body, tag)) {
      const sz = Number(node.getAttribute('sz') || 0);
      if (sz && sz < minStored) {
        node.setAttribute('sz', String(minStored));
        raised += 1;
      }
    }
  }
  // Inherited sizes (no sz attribute at all) are pinned to the floor too, but
  // only on runs that carry text — otherwise the placeholder would inherit the
  // (possibly tiny) layout style.
  for (const p of descendants(body, 'a:p')) {
    if (!paragraphText(p).trim()) continue;
    const own = firstRunFormat(p);
    if (!own) continue;
    if (!own.getAttribute('sz')) {
      own.setAttribute('sz', String(minStored));
      raised += 1;
    }
  }
  return raised;
}

/** Remove autofit so geometry stays deterministic (no renderer-side shrinking). */
export function stripAutofit(doc) {
  let removed = 0;
  for (const body of descendants(doc.documentElement, 'a:bodyPr')) {
    for (const child of elementChildren(body)) {
      if (child.nodeName === 'a:normAutofit' || child.nodeName === 'a:spAutoFit') {
        body.removeChild(child);
        removed += 1;
      }
    }
  }
  return removed;
}

/* ------------------------------------------------------------ slide chrome */

/**
 * Remove the pieces that belong to the *deck*, not the component: the title
 * text box and its rule, the footer bar and the slide background.
 */
export function removeSlideChrome(slideDoc, { crop = CROP } = {}) {
  const removed = [];
  const root = slideDoc.documentElement;

  // slide background (p:cSld/p:bg)
  const cSld = slideDoc.getElementsByTagName('p:cSld')[0];
  if (cSld) {
    for (const bg of [...cSld.childNodes]) {
      if (bg.nodeType === 1 && bg.nodeName === 'p:bg') {
        cSld.removeChild(bg);
        removed.push('background');
      }
    }
  }

  const records = walkShapes(slideDoc).filter((r) => r.depth === 0);
  for (const rec of records) {
    if (!rec.abs) continue;
    const name = rec.name;
    const b = rec.abs;
    const isFooter = rec.box && b.h <= 260000 && b.y >= crop.b - 2000 && b.w >= CANVAS.w * 0.9;
    const isTitleRule = rec.tag === 'p:cxnSp' && b.h <= 5000 && b.y <= 780000 && b.y >= 600000;
    const inTitleBand = rec.box && b.y + b.h <= crop.y + 2000 && b.h > 0;
    const isTitleBox = inTitleBand && rec.tag === 'p:sp' && shapeText(rec.node).trim() !== ''
      && b.y < 400000 && b.h < 700000;
    if (isFooter || isTitleRule || isTitleBox) {
      rec.node.parentNode.removeChild(rec.node);
      removed.push(name || rec.tag);
    }
  }
  return removed;
}

/* ------------------------------------------------------------------- slots */

function bodyInsetsPx(shape, scale) {
  const body = txBody(shape);
  const defaults = { l: 91440, r: 91440, t: 45720, b: 45720 };
  const get = (attr, fallback) => (body && body.getAttribute(attr) !== null ? Number(body.getAttribute(attr)) : fallback);
  const l = get('lIns', defaults.l);
  const r = get('rIns', defaults.r);
  const t = get('tIns', defaults.t);
  const b = get('bIns', defaults.b);
  return { l: (l * scale) / EMU_PER_PX, r: (r * scale) / EMU_PER_PX, t: (t * scale) / EMU_PER_PX, b: (b * scale) / EMU_PER_PX };
}

/** Pixels per point on the 1920x1080 design canvas. */
export const PX_PER_PT = 2;

const toPx = (emu) => emu / EMU_PER_PX;

/**
 * Capacity of a text shape in the final canvas: how many characters of
 * `fontPt` fit at `maxLines` lines, plus its box in px. Uses CJK em metrics
 * (1 em per character) and the 1.25 line-height the deck authors use.
 */
function isOpaqueShape(rec) {
  if (rec.tag === 'p:pic') return true;
  const pr = directChild(rec.node, 'p:spPr');
  if (!pr) return false;
  return elementChildren(pr).some((c) => c.nodeName === 'a:solidFill' || c.nodeName === 'a:gradFill' || c.nodeName === 'a:pattFill' || c.nodeName === 'a:blipFill');
}

function covers(rec, other) {
  if (other === rec) return true;
  if (rec.ancestors.includes(other)) return true;
  if (other.ancestors.includes(rec)) return true;
  return false;
}

/**
 * Width (in slide EMU) that stays visible for a text shape: shapes stacked on
 * top of it with an opaque fill and the same vertical band cut the free span.
 * Text is centred in its box, so the span around the box centre is what counts.
 */
export function freeWidth(rec, records) {
  let intervals = [[rec.abs.x, rec.abs.x + rec.abs.w]];
  for (const other of records) {
    if (other === rec || !other.abs) continue;
    if (other.index <= rec.index) continue; // only shapes painted above the text
    if (covers(rec, other)) continue;
    if (!isOpaqueShape(other)) continue;
    const b = rotatedAabb(other.abs);
    if (!b) continue;
    const overlapY = Math.min(b.y + b.h, rec.abs.y + rec.abs.h) - Math.max(b.y, rec.abs.y);
    if (overlapY < 0.5 * Math.min(b.h, rec.abs.h)) continue;
    const ix0 = Math.max(b.x, rec.abs.x);
    const ix1 = Math.min(b.x + b.w, rec.abs.x + rec.abs.w);
    if (ix1 <= ix0) continue;
    const next = [];
    for (const [a, z] of intervals) {
      if (ix1 <= a || ix0 >= z) {
        next.push([a, z]);
        continue;
      }
      if (ix0 > a) next.push([a, ix0]);
      if (ix1 < z) next.push([ix1, z]);
    }
    intervals = next;
  }
  const centre = rec.abs.x + rec.abs.w / 2;
  const host = intervals.find(([a, z]) => centre >= a && centre <= z) || intervals.sort((a, b) => (b[1] - b[0]) - (a[1] - a[0]))[0];
  return host ? host[1] - host[0] : rec.abs.w;
}

export function slotCapacity(rec, { lineHeight = 1.45, records = null } = {}) {
  const scale = rec.scale.x;
  const box = {
    x: toPx(rec.abs.x),
    y: toPx(rec.abs.y),
    w: toPx(rec.abs.w),
    h: toPx(rec.abs.h),
  };
  const insets = bodyInsetsPx(rec.node, scale);
  const visibleW = records ? toPx(freeWidth(rec, records)) : box.w;
  const noWrap = (txBody(rec.node)?.getAttribute('wrap') || '') === 'none';
  const usableW = Math.max(4, visibleW - insets.l - insets.r);
  const usableH = Math.max(4, box.h - insets.t - insets.b);
  const sizes = shapeFontSizes(rec.node, scale);
  const fontPt = sizes.length ? Math.max(...sizes) : 12;
  const lineBox = fontPt * PX_PER_PT * lineHeight;
  const maxLines = noWrap ? 1 : Math.max(1, Math.floor(usableH / lineBox));
  const charsPerLine = Math.max(1, Math.floor(usableW / (fontPt * PX_PER_PT)));
  return {
    box, fontPt, usableW, usableH, lineBox, maxLines, charsPerLine,
    maxChars: maxLines * charsPerLine,
    maxEm: maxLines * (usableW / (fontPt * PX_PER_PT)),
  };
}

function centre(box) {
  return { x: box.x + box.w / 2, y: box.y + box.h / 2 };
}

function pointInBox(p, b, pad = 0) {
  return p.x >= b.x - pad && p.x <= b.x + b.w + pad && p.y >= b.y - pad && p.y <= b.y + b.h + pad;
}

/**
 * Reading order (top→bottom, left→right) with rows of ±`rowPx` treated as one
 * row, as required by the manifest contract.
 */
export function sortReadingOrder(items, { rowPx = 30 } = {}) {
  const withCentres = items.map((it) => ({ it, c: centre(it.abs) })).sort((a, b) => a.c.y - b.c.y || a.c.x - b.c.x);
  const rows = [];
  let current = null;
  for (const entry of withCentres) {
    if (!current || Math.abs(entry.c.y - current.anchor) > rowPx) {
      current = { anchor: entry.c.y, items: [] };
      rows.push(current);
    }
    current.items.push(entry);
  }
  const out = [];
  for (const row of rows) {
    row.items.sort((a, b) => a.c.x - b.c.x);
    for (const entry of row.items) out.push(entry.it);
  }
  return out;
}

/** Chart / table graphic frames of a slide, in document order. */
export function graphicFrames(slideDoc) {
  const records = walkShapes(slideDoc);
  return records.filter((r) => {
    if (r.tag !== 'p:graphicFrame') return false;
    return descendants(r.node, 'c:chart').length > 0 || descendants(r.node, 'a:tbl').length > 0;
  }).map((r) => ({ ...r, isChart: descendants(r.node, 'c:chart').length > 0, isTable: descendants(r.node, 'a:tbl').length > 0 }));
}

/** Role heuristic for a text slot. */
export function inferRole({ sample, fontPt, maxLines }) {
  const text = String(sample || '').trim();
  if (!text) return 'body';
  if (isNumericText(text)) return 'number';
  if (text.length <= 2 && /^[%‰]$/.test(text)) return 'unit';
  const em = textWidthEm(text);
  if (fontPt >= 17 && em <= 14) return 'heading';
  if (em >= 26 || maxLines > 3) return 'body';
  if (fontPt <= 11.5) return 'caption';
  return 'label';
}

function boxGap(a, b) {
  const gx = Math.max(0, Math.max(a.x, b.x) - Math.min(a.x + a.w, b.x + b.w));
  const gy = Math.max(0, Math.max(a.y, b.y) - Math.min(a.y + a.h, b.y + b.h));
  return { gx, gy };
}

/**
 * Assign logical groups to slots: siblings inside the same container shape
 * (card, panel, group) share a group id; leftover slots that sit next to each
 * other with a tight gap are clustered by proximity.
 */
export function assignGroups(slotRecs, allRecs) {
  const px = (b) => ({ x: toPx(b.x), y: toPx(b.y), w: toPx(b.w), h: toPx(b.h) });
  const slotBoxes = new Map(slotRecs.map((r) => [r, px(r.abs)]));
  const containers = allRecs
    .filter((r) => r.abs)
    .map((r) => ({ rec: r, box: px(r.abs) }))
    .filter((c) => c.box.w > 0 && c.box.h > 0);

  const owner = new Map();
  for (const rec of slotRecs) {
    const b = slotBoxes.get(rec);
    const c = centre(b);
    let best = null;
    for (const cand of containers) {
      if (cand.rec.node === rec.node) continue;
      const cb = cand.box;
      const area = cb.w * cb.h;
      const ownArea = b.w * b.h;
      if (area < ownArea * 0.9) continue;
      if (!pointInBox(c, cb, 2)) continue;
      // a group only counts when the slot is a real descendant of it
      const descendant = cand.rec.tag === 'p:grpSp' && rec.ancestors?.includes(cand.rec);
      if (!descendant) {
        // otherwise the container must geometrically enclose the slot
        const covers = b.x >= cb.x - 4 && b.y >= cb.y - 4
          && b.x + b.w <= cb.x + cb.w + 4 && b.y + b.h <= cb.y + cb.h + 4;
        if (!covers) continue;
      }
      if (!best || area < best.area) best = { rec: cand.rec, box: cb, area };
    }
    owner.set(rec, best ? best.rec : null);
  }

  // a container that holds most slots is the page background, not a card
  const counts = new Map();
  for (const [, own] of owner) if (own) counts.set(own, (counts.get(own) || 0) + 1);
  const maxCount = slotRecs.length * 0.6;
  for (const [rec, own] of owner) if (own && counts.get(own) > maxCount) owner.set(rec, null);

  // proximity clustering for slots without a container
  const free = slotRecs.filter((r) => !owner.get(r));
  const key = new Map(free.map((r) => [r, r]));
  const find = (r) => {
    let cur = key.get(r) || r;
    while (cur !== key.get(cur)) cur = key.get(cur);
    return cur;
  };
  const union = (a, b) => {
    const ra = find(a);
    const rb = find(b);
    if (ra !== rb) key.set(ra, rb);
  };
  for (let i = 0; i < free.length; i += 1) {
    for (let j = i + 1; j < free.length; j += 1) {
      const a = slotBoxes.get(free[i]);
      const b = slotBoxes.get(free[j]);
      const { gx, gy } = boxGap(a, b);
      const overlapX = Math.min(a.x + a.w, b.x + b.w) - Math.max(a.x, b.x);
      const overlapY = Math.min(a.y + a.h, b.y + b.h) - Math.max(a.y, b.y);
      const sideBySide = gx <= 20 && overlapY >= Math.min(a.h, b.h) * 0.35;
      const stacked = gy <= 16 && overlapX >= Math.min(a.w, b.w) * 0.35;
      if (sideBySide || stacked) union(free[i], free[j]);
    }
  }
  const clusters = new Map();
  for (const rec of free) {
    const root = find(rec);
    if (!clusters.has(root)) clusters.set(root, []);
    clusters.get(root).push(rec);
  }
  for (const members of clusters.values()) {
    if (members.length < 2) continue;
    const container = { tag: 'p:cluster', node: members[0].node, members };
    for (const m of members) owner.set(m, container);
  }

  // name the groups in reading order of their first slot
  const groupIndex = new Map();
  const names = new Map();
  for (const rec of slotRecs) {
    const own = owner.get(rec);
    if (!own) continue;
    const members = slotRecs.filter((r) => owner.get(r) === own);
    if (members.length < 2) continue;
    if (!groupIndex.has(own)) groupIndex.set(own, groupIndex.size + 1);
    names.set(rec, `item${groupIndex.get(own)}`);
  }
  return names;
}

/**
 * Build slot records for a cleaned slide (after fitting): reading order,
 * group ids, capacity and roles.
 */
export function collectSlots(slideDoc) {
  const records = walkShapes(slideDoc);
  const textRecs = records.filter((r) => r.tag === 'p:sp' && r.abs && shapeText(r.node).trim() !== '');
  const ordered = sortReadingOrder(textRecs);
  const groups = assignGroups(ordered, records);
  const slots = ordered.map((rec, index) => {
    const cap = slotCapacity(rec, { records });
    const text = shapeText(rec.node);
    return {
      key: `s${String(index + 1).padStart(2, '0')}`,
      rec,
      text,
      cap,
      group: groups.get(rec) || null,
      role: inferRole({ sample: text, fontPt: cap.fontPt, maxLines: cap.maxLines }),
    };
  });
  const frames = graphicFrames(slideDoc).filter((f) => f.isChart);
  const charts = frames
    .sort((a, b) => centre(pxBox(a.abs)).y - centre(pxBox(b.abs)).y || centre(pxBox(a.abs)).x - centre(pxBox(b.abs)).x)
    .map((rec, index) => ({ key: `ch${index + 1}`, rec }));
  return { slots, charts, records };
}

export function pxBox(abs) {
  return { x: toPx(abs.x), y: toPx(abs.y), w: toPx(abs.w), h: toPx(abs.h) };
}

/**
 * Clamp text insets so tight diagram labels keep room for their glyphs.
 * The source deck uses 19 px insets on boxes that are only ~30 px tall once
 * scaled, which would leave no line box at the 11 pt minimum; a small uniform
 * margin keeps labels inside their shapes without touching the design.
 */
export function clampTextInsets(slideDoc, { maxLR = 45720, maxTB = 18288 } = {}) {
  let changed = 0;
  for (const body of descendants(slideDoc.documentElement, 'a:bodyPr')) {
    for (const [attr, cap] of [['lIns', maxLR], ['rIns', maxLR], ['tIns', maxTB], ['bIns', maxTB]]) {
      const current = body.getAttribute(attr);
      if (current === null) {
        body.setAttribute(attr, String(cap));
        changed += 1;
      } else if (Number(current) > cap) {
        body.setAttribute(attr, String(cap));
        changed += 1;
      }
    }
  }
  return changed;
}

/** Safe drawing area in px (inside the frame, above the footer rule). */
export const SAFE_PX = Object.freeze({ x: 110, y: 90, r: 1810, b: 985 });

/**
 * Grow a text shape by `dx`/`dy` canvas px (keeping its centre), clamped to the
 * safe area. Used as a last resort for labels whose box is a hair too small
 * for a single line at the minimum font size.
 */
export function growShapeBox(rec, dx = 0, dy = 0) {
  if (!rec.abs || !rec.box) return false;
  const sx = rec.scale.x;
  const sy = rec.scale.y;
  const growX = (dx * EMU_PER_PX) / sx;
  const growY = (dy * EMU_PER_PX) / sy;
  const absW = rec.abs.w + growX * sx;
  const absH = rec.abs.h + growY * sy;
  let absX = rec.abs.x - (growX * sx) / 2;
  let absY = rec.abs.y - (growY * sy) / 2;
  const minX = SAFE_PX.x * EMU_PER_PX;
  const minY = SAFE_PX.y * EMU_PER_PX;
  const maxX = SAFE_PX.r * EMU_PER_PX;
  const maxY = SAFE_PX.b * EMU_PER_PX;
  if (absX < minX) absX = minX;
  if (absY < minY) absY = minY;
  if (absX + absW > maxX) absX = Math.max(minX, maxX - absW);
  if (absY + absH > maxY) absY = Math.max(minY, maxY - absH);
  setLocalBox(rec.node, {
    x: (absX - rec.offset.x) / sx,
    y: (absY - rec.offset.y) / sy,
    w: absW / sx,
    h: absH / sy,
  });
  return true;
}
