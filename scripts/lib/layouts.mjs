/**
 * Native layouts for the content-agnostic deck.
 *
 * Every layout is built from editable native shapes on the paper plate: no
 * rasterised text, no slide-level decoration beyond what the layout draws. All
 * coordinates are in the 1920x1080 design space (1 px = 6350 EMU) and every
 * layout adapts its type scale to the amount of content it receives.
 *
 * The frame, paper, gold hairline and ribbon come from the rendered background;
 * layouts only add the title zone (y 90..180), a gold rule under it, the content
 * area (y 200..985) and the footer (rule at y 994, page number at y ~1010).
 */
import * as K from '@office-kit/pptx';
import { PALETTE, SAFE, px2emu as px } from './palette.mjs';

const FONT = 'Microsoft YaHei';

/** Coerce anything to a trimmed string (content.json values are untrusted). */
function str(v) {
  return typeof v === 'string' ? v : v === undefined || v === null ? '' : String(v);
}

export const INK = '#2B2B2B';
export const MUTED = '#6B6557';
export const DIM = '#8C8272';
export const HAIR = '#D9CDB6';

/** Geometry shared by all layouts (design px). */
export const G = Object.freeze({
  left: SAFE.left,
  right: 1920 - SAFE.right,
  width: 1920 - SAFE.left - SAFE.right,
  titleTop: 90,
  titleBottom: 190,
  ruleY: 196,
  contentTop: 200,
  contentBottom: 985,
  bodyTop: 214,
  bodyBottom: 958,
  footerRuleY: SAFE.footerY,
  footerTextTop: 998,
  footerTextH: 36,
});

/** Layout names accepted in content.json. */
export const LAYOUTS = Object.freeze([
  'cover',
  'agenda',
  'section',
  'bullets',
  'highlight',
  'image-text',
  'gallery',
  'evidence',
  'closing',
  'component',
  'component-title-zone',
]);

/* ---------------------------------------------------------------- */
/* Measurements                                                      */
/* ---------------------------------------------------------------- */

/** Approximate advance width of `text` in em (1 em = the font size). */
export function emWidth(text) {
  let w = 0;
  for (const ch of String(text ?? '')) {
    const cp = ch.codePointAt(0);
    if (cp >= 0x2e80) w += 1; // CJK, kana, fullwidth punctuation
    else if (ch === ' ') w += 0.3;
    else if (/[A-Z0-9]/.test(ch)) w += 0.62;
    else if (/[a-z]/.test(ch)) w += 0.52;
    else w += 0.45;
  }
  return w;
}

/**
 * 1 pt is 2 design px. A rendered CJK line box is ~2.9 x pt with the default
 * insets, so the default factor leaves that headroom for every estimate.
 */
export function lineHeightPx(size, factor = 1.45) {
  return size * 2 * factor;
}

/** Height (px) that safely holds `lines` lines of `size` pt, insets included. */
export function lineBox(size, lines = 1) {
  return Math.ceil(size * 3.08 * lines + 12);
}

/** Number of wrapped lines `text` needs inside `boxW` px at `size` pt. */
export function countLines(text, boxW, size) {
  const perEmPx = size * 2;
  const usable = Math.max(perEmPx, boxW * 0.985 - 2);
  const widthPx = emWidth(text) * perEmPx;
  return Math.max(1, Math.ceil(widthPx / usable - 0.02));
}

/** Largest size from `sizes` (descending) whose single line fits `boxW`. */
export function fitOneLine(text, boxW, sizes) {
  for (const size of sizes) {
    if (emWidth(text) * size * 2 <= boxW) return size;
  }
  return sizes[sizes.length - 1];
}

/** Largest size whose wrapped block fits `boxW` x `boxH`. */
export function fitBlock(text, boxW, boxH, sizes, factor = 1.45) {
  for (const size of sizes) {
    const lines = countLines(text, boxW, size);
    if (lines * lineHeightPx(size, factor) <= boxH) return size;
  }
  return sizes[sizes.length - 1];
}

/**
 * Like {@link fitBlock} but rejects sizes that leave a stub line (an orphan of
 * one or two characters) — a smaller size often fits the whole sentence on one
 * line, which reads far better than a dangling punctuation mark.
 */
export function fitBalanced(text, boxW, boxH, sizes, factor = 1.45) {
  for (const size of sizes) {
    const lines = countLines(text, boxW, size);
    if (lines * lineHeightPx(size, factor) > boxH) continue;
    if (lines === 1) return size;
    const total = emWidth(text);
    const perLine = Math.max(1, boxW / (size * 2));
    const last = total - (lines - 1) * perLine;
    if (last >= perLine * 0.4) return size;
  }
  return sizes[sizes.length - 1];
}

/* ---------------------------------------------------------------- */
/* Shape helpers                                                     */
/* ---------------------------------------------------------------- */

function run(text, format) {
  return { text: String(text ?? ''), format: { font: FONT, fontEastAsian: FONT, ...format } };
}

/**
 * Add a text box with rich paragraphs.
 * @param {object} slide
 * @param {{x:number,y:number,w:number,h:number}} box design px
 * @param {Array<{runs:Array<{text:string,format:object}>, align?:string}>} paragraphs
 * @param {object} [opts] anchor, align, lineSpacing, spaceAfter, name, margins
 */
export function addText(slide, box, paragraphs, opts = {}) {
  const shape = K.addSlideTextBox(slide, {
    x: px(box.x),
    y: px(box.y),
    w: px(Math.max(1, box.w)),
    h: px(Math.max(1, box.h)),
    text: '',
    name: opts.name || 'text',
  });
  K.setShapeTextAutoFit(shape, 'none');
  K.setShapeTextWrap(shape, 'square');
  K.setShapeParagraphs(shape, paragraphs.map((p) => ({ runs: p.runs, align: p.align })));
  K.setShapeTextAnchor(shape, opts.anchor || 'top');
  const margins = opts.margins || { left: 0, right: 0, top: 0, bottom: 0 };
  K.setShapeTextMargins(shape, margins);
  if (opts.align) K.setShapeAlignment(shape, opts.align);
  paragraphs.forEach((p, i) => {
    if (opts.lineSpacing) K.setParagraphLineSpacing(shape, i, { kind: 'pct', value: opts.lineSpacing });
    if (opts.spaceBefore || opts.spaceAfter) {
      K.setParagraphSpacing(shape, i, { beforePts: opts.spaceBefore || null, afterPts: opts.spaceAfter || null });
    }
  });
  return shape;
}

/** A bullet is either a plain string or `{head, text}` (head set in lacquer red). */
function bulletParagraph(item, size) {
  if (item && typeof item === 'object' && (str(item.head) || str(item.text))) {
    const head = str(item.head);
    const text = str(item.text);
    const runs = [];
    if (head) runs.push(run(head, { size, bold: true, color: PALETTE.red700 }));
    if (head && text) runs.push(run('　', { size, color: MUTED }));
    if (text) runs.push(run(text, { size, color: INK }));
    return { runs };
  }
  return para(str(item), { size, color: INK });
}

/** Single-style paragraph list for simple cases. */
export function para(text, format, align) {
  return { runs: [run(text, format)], align };
}

/** Add a filled rectangle with no outline. */
export function addRect(slide, box, { fill, opacity, name } = {}) {
  const shape = K.addSlideShape(slide, {
    preset: 'rect',
    x: px(box.x),
    y: px(box.y),
    w: px(Math.max(1, box.w)),
    h: px(Math.max(1, box.h)),
    name: name || 'rule',
  });
  K.clearShapeStroke(shape);
  if (fill) K.setShapeFill(shape, { color: fill, opacity });
  else K.clearShapeFill(shape);
  return shape;
}

/** Add a hairline rule (horizontal or vertical). */
export function addRule(slide, { x, y, w = 1, h = 1, color = PALETTE.gold, opacity = 1, name = 'rule' }) {
  return addRect(slide, { x, y, w, h }, { fill: color, opacity, name });
}

/** A small lacquer diamond used as a bullet marker. */
export function addDiamond(slide, { x, y, size = 14, color = PALETTE.red500, name = 'marker' }) {
  const shape = K.addSlideShape(slide, {
    preset: 'diamond',
    x: px(x),
    y: px(y),
    w: px(size),
    h: px(size),
    name,
  });
  K.clearShapeStroke(shape);
  K.setShapeFill(shape, { color });
  return shape;
}

/* ---------------------------------------------------------------- */
/* Sheet: one slide's drawing surface                                */
/* ---------------------------------------------------------------- */

/**
 * Drawing surface bound to one slide. `env` carries the presentation-level
 * pieces the layouts must not know about: page numbers, metadata, art titles and
 * illustration placement.
 */
export class Sheet {
  constructor(slide, env = {}) {
    this.slide = slide;
    this.env = env;
  }

  /**
   * Draw a title. With `env.artTitle` the title becomes a PNG (alt text carries
   * the plain string); otherwise it is native bold text sized to its box.
   */
  title(kind, box, text, opts = {}) {
    if (!text) return null;
    const style = opts.artStyle || this.env.artStyle;
    const allowArt = (kind === 'cover' || kind === 'section' || kind === 'closing') && this.env.artTitle;
    if (allowArt) {
      const drawn = this.env.artTitle(text, box, {
        style,
        align: opts.align || 'left',
        minHeight: opts.minHeight,
        maxHeight: opts.maxHeight,
      });
      if (drawn) return drawn;
    }
    const sizes = opts.sizes || [40, 38, 36, 34, 32, 30, 28];
    const size = fitOneLine(text, opts.maxWidth ? Math.min(box.w, opts.maxWidth) : box.w, sizes);
    const shape = addText(this.slide, box, [para(text, {
      size,
      bold: true,
      color: opts.color || PALETTE.navy,
    })], {
      name: 'title',
      anchor: opts.anchor || 'bottom',
      align: opts.align || 'left',
    });
    if (opts.letterSpacing) K.setShapeTextFormat(shape, { spc: opts.letterSpacing });
    return shape;
  }

  /** The title zone every titled layout shares: title, accent tick, gold rule. */
  header(title, opts = {}) {
    const box = { x: G.left, y: G.titleTop, w: G.width, h: G.titleBottom - G.titleTop };
    const shape = this.title('standard', box, title, {
      sizes: opts.sizes || [36, 34, 32, 30, 28],
      ...opts,
    });
    addRule(this.slide, { x: G.left, y: G.ruleY, w: 96, h: 4, color: PALETTE.red500, name: 'rule-title-tick' });
    addRule(this.slide, { x: G.left + 96, y: G.ruleY + 1, w: G.width - 96, h: 2, color: PALETTE.gold, opacity: 0.45, name: 'rule-title' });
    return shape;
  }

  /** Footer rule, page number and optional footer text. */
  footer() {
    const { pageNo, total, meta } = this.env;
    addRule(this.slide, { x: G.left, y: G.footerRuleY, w: 72, h: 3, color: PALETTE.red500, name: 'rule-footer-tick' });
    addRule(this.slide, { x: G.left + 72, y: G.footerRuleY + 1, w: G.width - 72, h: 1.5, color: PALETTE.gold, opacity: 0.35, name: 'rule-footer' });
    if (pageNo) {
      const totalText = total ? ` / ${String(total).padStart(2, '0')}` : '';
      addText(this.slide, { x: G.right - 260, y: G.footerTextTop, w: 260, h: G.footerTextH }, [{
        runs: [
          run(String(pageNo).padStart(2, '0'), { size: 14, color: PALETTE.red600 }),
          run(totalText, { size: 14, color: DIM }),
        ],
        align: 'right',
      }], { name: 'footer-page', align: 'right', anchor: 'top' });
    }
    const note = meta && (meta.footer || '');
    if (note) {
      addText(this.slide, { x: G.left, y: G.footerTextTop, w: 1100, h: G.footerTextH }, [
        para(note, { size: 14, color: MUTED }),
      ], { name: 'footer-text', anchor: 'top' });
    }
  }

  /**
   * Hand an illustration box to the build core (placeholder in pass 1, picture in
   * pass 2). Layouts describe the box and role; the build owns the pixels.
   */
  illustration(box, data, role) {
    const ill = data && data.illustration;
    if (!ill || !this.env.placeIllustration) return null;
    return this.env.placeIllustration(this.slide, box, ill, role, this.env);
  }

  /** Place a real photograph or supplied graphic (no keying, no tinting). */
  photo(box, spec, kind = 'photo') {
    if (!spec || !this.env.placePhoto) return null;
    return this.env.placePhoto(this.slide, box, spec, kind);
  }

  /** Embed a video clip with its poster frame. */
  video(box, spec) {
    if (!spec || !this.env.placeVideo) return null;
    return this.env.placeVideo(this.slide, box, spec);
  }

  /** Pixel size of a supplied photo/clip, so the layout can shape its box. */
  mediaSize(spec) {
    if (!spec || !this.env.mediaSize) return null;
    return this.env.mediaSize(spec);
  }

  /** Draw the deck mark (meta.logo) inside `box`, contained. */
  logo(box) {
    if (!this.env.placeLogo) return null;
    return this.env.placeLogo(this.slide, box);
  }
}

/* ---------------------------------------------------------------- */
/* Layouts                                                           */
/* ---------------------------------------------------------------- */

/**
 * Illustration slot every layout offers, in design px. The build needs the box
 * before drawing (to size the prompt and process the file), so it lives here.
 */
export function illustrationBox(kind, data = {}) {
  switch (kind) {
    case 'cover':
      return { x: 1010, y: 196, w: 740, h: 664, role: 'cover' };
    case 'section':
      return { x: 1010, y: 214, w: 740, h: 744, role: 'section' };
    case 'image-text':
      return data.imageSide === 'left'
        ? { x: G.left, y: 214, w: 690, h: 744, role: 'highlight' }
        : { x: 1060, y: 214, w: 690, h: 744, role: 'highlight' };
    case 'highlight':
      return { x: 1340, y: 214, w: 400, h: 400, role: 'highlight' };
    case 'component':
      return { x: 1470, y: 86, w: 340, h: 94, role: 'highlight' };
    default:
      return null;
  }
}

function layoutCover(sheet, data) {
  const { slide } = sheet;
  sheet.logo({ x: G.left, y: 104, w: 220, h: 46 });
  addRule(slide, { x: G.left, y: 214, w: 150, h: 5, color: PALETTE.gold, name: 'cover-tick' });
  const points = (Array.isArray(data.points) ? data.points : [])
    .map((p) => (typeof p === 'string' ? { head: p, text: '' } : p || {}))
    .filter((p) => str(p.head) || str(p.text))
    .slice(0, 3);
  const hasPoints = points.length > 0;
  const titleBox = { x: G.left, y: 244, w: 820, h: hasPoints ? 196 : 236 };
  sheet.title('cover', titleBox, data.title, {
    sizes: [44, 42, 40, 38, 36],
    color: PALETTE.navy,
    anchor: 'bottom',
    maxHeight: hasPoints ? 206 : 236,
  });
  const subtitleTop = hasPoints ? 452 : 508;
  if (data.subtitle) {
    const size = fitBlock(data.subtitle, 780, 110, [26, 24, 22, 20]);
    addText(slide, { x: G.left, y: subtitleTop, w: 800, h: 110 }, [
      para(data.subtitle, { size, color: MUTED }),
    ], { name: 'cover-subtitle', lineSpacing: 1.1 });
  }
  if (hasPoints) {
    const colW = 282;
    const gap = 18;
    const top = 592;
    points.forEach((point, i) => {
      const x = G.left + i * (colW + gap);
      addRule(slide, { x, y: top, w: 46, h: 3, color: PALETTE.red500, name: `cover-point-tick-${i + 1}` });
      const headSize = fitOneLine(str(point.head), colW, [20, 19, 18, 17]);
      const headH = lineBox(headSize);
      addText(slide, { x, y: top + 16, w: colW, h: headH }, [
        para(str(point.head), { size: headSize, bold: true, color: PALETTE.navy }),
      ], { name: `cover-point-head-${i + 1}` });
      const text = str(point.text);
      if (text) {
        const size = fitBlock(text, colW, 110, [16, 15, 14, 13]);
        addText(slide, { x, y: top + 16 + headH + 4, w: colW, h: lineBox(size, countLines(text, colW, size)) }, [
          para(text, { size, color: MUTED }),
        ], { name: `cover-point-text-${i + 1}`, lineSpacing: 1.16 });
      }
    });
  }
  const metaY = hasPoints ? 812 : 654;
  addRule(slide, { x: G.left, y: metaY, w: 88, h: 3, color: PALETTE.red500, name: 'cover-rule' });
  const presenter = data.presenter || (sheet.env.meta && sheet.env.meta.author) || '';
  if (presenter) {
    addText(slide, { x: G.left, y: metaY + 18, w: 760, h: 60 }, [
      para(presenter, { size: 20, bold: true, color: PALETTE.navy }),
    ], { name: 'cover-presenter' });
  }
  const date = data.date || (sheet.env.meta && sheet.env.meta.date) || '';
  if (date) {
    addText(slide, { x: G.left, y: metaY + 84, w: 760, h: 50 }, [
      para(date, { size: 14, color: MUTED }),
    ], { name: 'cover-date' });
  }
  if (data.photo) sheet.photo(illustrationBox('cover'), data.photo, 'cover');
  else sheet.illustration(illustrationBox('cover'), data, 'cover');
}

function layoutAgenda(sheet, data) {
  const { slide } = sheet;
  sheet.header(data.title || '目录');
  const items = (data.items || []).slice(0, 9);
  const n = Math.max(1, items.length);
  const top = G.bodyTop;
  const rowH = (G.bodyBottom - top) / n;
  const numSize = n <= 3 ? 40 : n <= 4 ? 36 : n <= 5 ? 32 : n <= 6 ? 28 : 26;
  const titleSize = n <= 3 ? 28 : n <= 4 ? 26 : n <= 5 ? 24 : 22;
  const descSize = n <= 4 ? 19 : 18;
  const titleH = lineHeightPx(titleSize);
  const deskH = lineHeightPx(descSize);
  const gap = n <= 4 ? 14 : 10;
  const blockH = titleH + deskH + gap;
  const numH = Math.round(numSize * 2.7) + 4;
  items.forEach((item, i) => {
    const y = top + i * rowH;
    const blockTop = y + Math.max(0, (rowH - blockH) / 2);
    const title = typeof item === 'string' ? item : item.title || '';
    const desc = typeof item === 'string' ? '' : item.desc || '';
    addText(slide, { x: G.left, y: blockTop + titleH - numH, w: 118, h: numH }, [
      para(String(i + 1).padStart(2, '0'), { size: numSize, bold: true, color: PALETTE.red500 }),
    ], { name: `agenda-num-${i + 1}`, anchor: 'bottom' });
    addText(slide, { x: G.left + 132, y: blockTop, w: G.width - 132, h: titleH + 8 }, [
      para(title, { size: titleSize, bold: true, color: PALETTE.navy }),
    ], { name: `agenda-title-${i + 1}`, lineSpacing: 1 });
    if (desc) {
      addText(slide, { x: G.left + 132, y: blockTop + titleH + gap, w: G.width - 160, h: deskH + 8 }, [
        para(desc, { size: descSize, color: MUTED }),
      ], { name: `agenda-desc-${i + 1}`, lineSpacing: 1.05 });
    }
    if (i < n - 1) {
      addRule(slide, { x: G.left + 132, y: y + rowH - 1, w: G.width - 132, h: 1, color: HAIR, opacity: 0.9, name: `agenda-sep-${i + 1}` });
    }
  });
}

function layoutSection(sheet, data) {
  const { slide } = sheet;
  const number = String(data.number ?? '').trim();
  if (number) {
    addText(slide, { x: G.left, y: 208, w: 360, h: 258 }, [
      para(number, { size: 88, bold: true, color: PALETTE.red500 }),
    ], { name: 'section-number', anchor: 'top' });
    addRule(slide, { x: G.left, y: 466, w: 132, h: 4, color: PALETTE.gold, name: 'section-rule' });
  } else {
    addRule(slide, { x: G.left, y: 252, w: 132, h: 4, color: PALETTE.gold, name: 'section-rule' });
  }
  const titleTop = number ? 496 : 296;
  const titleBox = { x: G.left, y: titleTop, w: 810, h: 236 };
  sheet.title('section', titleBox, data.title, {
    sizes: [44, 42, 40, 38, 36],
    color: PALETTE.navy,
    anchor: 'top',
    maxHeight: 230,
    minHeight: 150,
  });
  if (data.subtitle) {
    const size = fitBlock(data.subtitle, 760, 150, [22, 20, 18]);
    addText(slide, { x: G.left, y: 772, w: 780, h: 150 }, [
      para(data.subtitle, { size, color: MUTED }),
    ], { name: 'section-subtitle', lineSpacing: 1.12 });
  }
  sheet.illustration(illustrationBox('section'), data, 'section');
}

function layoutBullets(sheet, data) {
  const { slide } = sheet;
  sheet.header(data.title);
  const bullets = (data.bullets || []).slice(0, 8);
  const n = Math.max(1, bullets.length);
  let top = G.bodyTop;
  if (data.lead) {
    const size = fitBlock(data.lead, G.width - 20, 48, [22, 20, 18]);
    addText(slide, { x: G.left + 36, y: G.titleBottom + 22, w: G.width - 36, h: lineHeightPx(size) }, [
      para(data.lead, { size, color: MUTED }),
    ], { name: 'lead', lineSpacing: 1 });
    addRule(slide, { x: G.left, y: G.titleBottom + 84, w: 56, h: 2, color: PALETTE.gold, name: 'lead-rule' });
    top = G.titleBottom + 132;
  }
  // Type scale by count, then shrink the description if the row cannot hold it.
  const headSize = n <= 2 ? 28 : n <= 3 ? 26 : n <= 4 ? 24 : 22;
  let textSize = n <= 4 ? 20 : 19;
  const rowH = (G.bodyBottom - top) / n;
  const avail = rowH - lineHeightPx(headSize) * 1.05 - 16;
  const longest = bullets.reduce((acc, b) => {
    const text = typeof b === 'string' ? b : b.text || '';
    return emWidth(text) > emWidth(acc) ? text : acc;
  }, '');
  while (textSize > 17 && countLines(longest, G.width - 150, textSize) * lineHeightPx(textSize, 1.2) > avail) {
    textSize -= 1;
  }

  bullets.forEach((item, i) => {
    const y = top + i * rowH;
    const bullet = typeof item === 'string' ? { head: '', text: item } : item;
    addDiamond(slide, { x: G.left + 2, y: y + 6, size: 13 });
    let cursor = y;
    if (bullet.head) {
      addText(slide, { x: G.left + 36, y: cursor, w: G.width - 36, h: lineHeightPx(headSize) * 1.1 }, [
        para(bullet.head, { size: headSize, bold: true, color: PALETTE.red700 }),
      ], { name: `bullet-head-${i + 1}`, lineSpacing: 1 });
      cursor += lineHeightPx(headSize) * 1.12;
    }
    if (bullet.text) {
      addText(slide, { x: G.left + 36, y: cursor + (bullet.head ? 8 : 0), w: G.width - 60, h: rowH - (cursor - y) - 6 }, [
        para(bullet.text, { size: textSize, color: INK }),
      ], { name: `bullet-text-${i + 1}`, lineSpacing: 1.18 });
    }
    if (i < n - 1) {
      addRule(slide, { x: G.left + 36, y: y + rowH - 2, w: G.width - 36, h: 1, color: HAIR, opacity: 0.85, name: `bullet-sep-${i + 1}` });
    }
  });
}

function layoutHighlight(sheet, data) {
  const { slide } = sheet;
  sheet.header(data.title);
  const hasSpot = Boolean(data.illustration);
  const statementW = hasSpot ? 1180 : G.width - 44;
  const statement = String(data.statement || '');
  const zone = { x: G.left + 36, y: G.bodyTop, w: statementW, h: 356 };
  const size = fitBalanced(statement, statementW, zone.h, [38, 36, 34, 32, 30, 28]);
  const lines = countLines(statement, statementW, size);
  const barH = Math.min(zone.h, Math.max(96, lines * lineHeightPx(size)));
  addRule(slide, { x: G.left, y: zone.y + (zone.h - barH) / 2, w: 6, h: barH, color: PALETTE.gold, name: 'statement-rule' });
  addText(slide, zone, [
    para(statement, { size, bold: true, color: PALETTE.navy }),
  ], { name: 'statement', anchor: 'center', lineSpacing: 1.06 });

  if (hasSpot) sheet.illustration(illustrationBox('highlight'), data, 'highlight');

  const points = (data.points || []).filter(Boolean);
  if (points.length) {
    const wide = G.width - (hasSpot ? 420 : 0);
    const cols = Math.min(3, points.length);
    const rows = Math.ceil(points.length / cols);
    const gap = 46;
    const cellW = (wide - gap * (cols - 1)) / cols;
    const areaTop = rows === 1 ? 636 : 566;
    addRule(slide, { x: G.left, y: areaTop - 56, w: wide, h: 1, color: PALETTE.gold, opacity: 0.3, name: 'points-divider' });
    const cellH = Math.min(146, (G.bodyBottom - areaTop) / rows);
    points.forEach((point, i) => {
      const col = i % cols;
      const rowI = Math.floor(i / cols);
      const x = G.left + col * (cellW + gap);
      const y = areaTop + rowI * (cellH + 40);
      addRule(slide, { x, y, w: cellW, h: 2, color: PALETTE.gold, opacity: 0.55, name: `point-rule-${i + 1}` });
      addDiamond(slide, { x, y: y + 32, size: 12 });
      const pSize = fitBlock(point, cellW - 30, cellH - 34, [22, 21, 20, 19, 18]);
      addText(slide, { x: x + 26, y: y + 20, w: cellW - 26, h: cellH - 24 }, [
        para(point, { size: pSize, color: INK }),
      ], { name: `point-${i + 1}`, lineSpacing: 1.15 });
    });
  }
}

function layoutImageText(sheet, data) {
  const { slide } = sheet;
  sheet.header(data.title);
  const left = data.imageSide === 'right' || data.imageSide === undefined ? true : false;
  const bodyTop = G.bodyTop + 14;
  const textBox = left
    ? { x: G.left, y: bodyTop, w: 880, h: G.bodyBottom - bodyTop }
    : { x: 880 + G.left - 110, y: bodyTop, w: 880, h: G.bodyBottom - bodyTop };
  const mediaArea = illustrationBox('image-text', data);
  const spec = data.video || data.photo || null;
  const dims = spec ? sheet.mediaSize(spec) : null;
  const caption = data.video ? str(data.video.caption) : '';
  const source = data.video ? str(data.video.source) : data.photo ? str(data.photo.caption) : '';
  const sourceLines = source ? countLines(source, mediaArea.w, 13) : 0;
  const captionH = caption || source ? lineBox(15, 1) + lineBox(13, Math.max(1, sourceLines)) + 6 : 0;
  let mediaBox = { ...mediaArea };
  if (dims) {
    const ratio = dims.width / Math.max(1, dims.height);
    mediaBox.h = Math.min(mediaArea.h, Math.round(mediaArea.w / ratio));
  }
  mediaBox.h = Math.min(mediaBox.h, mediaArea.h - captionH);
  if (data.video) sheet.video(mediaBox, data.video);
  else if (data.photo) sheet.photo(mediaBox, data.photo, 'photo');
  else if (data.illustration) sheet.illustration(mediaArea, data, 'highlight');
  if ((data.video || data.photo) && captionH) {
    addText(slide, { x: mediaBox.x, y: mediaBox.y + mediaBox.h + 12, w: mediaBox.w, h: captionH - 8 }, [
      para(caption, { size: 15, bold: true, color: PALETTE.red700 }),
      para(source, { size: 13, color: DIM }),
    ], { name: 'media-caption', lineSpacing: 1.12 });
  }
  const bullets = (data.bullets || []).filter(Boolean);
  const body = String(data.body || '');
  const hasBody = body.length > 0;
  const maxBodyH = bullets.length ? Math.max(160, textBox.h * 0.45) : textBox.h;
  let bodyH = maxBodyH;
  if (hasBody) {
    const size = fitBlock(body, textBox.w - 10, maxBodyH, [22, 21, 20, 19, 18]);
    bodyH = Math.min(maxBodyH, Math.ceil(countLines(body, textBox.w - 10, size) * 1.08) * size * 2.9 + 10);
    addText(slide, { x: textBox.x, y: textBox.y, w: textBox.w, h: bodyH }, [
      para(body, { size, color: INK }),
    ], { name: 'body', lineSpacing: 1.2 });
  }
  if (bullets.length) {
    const top = hasBody ? textBox.y + bodyH + 34 : textBox.y;
    addRule(slide, { x: textBox.x, y: top - 20, w: 64, h: 2, color: PALETTE.gold, name: 'body-rule' });
    const size = bullets.length <= 3 ? 21 : 20;
    const plain = bullets.map((item) => (item && typeof item === 'object'
      ? `${str(item.head)}${str(item.head) && str(item.text) ? '　' : ''}${str(item.text)}`
      : str(item)));
    const heights = plain.map((text) => {
      const lines = countLines(text, textBox.w - 28, size);
      return Math.max(lineBox(size, lines), lineBox(size, 1) + 8);
    });
    const total = heights.reduce((sum, h) => sum + h, 0);
    const slack = Math.max(0, G.bodyBottom - top - total);
    const gap = Math.min(56, slack / Math.max(1, bullets.length));
    // a short list reads better optically centred than pinned to the title rule
    const blockH = total + gap * (bullets.length - 1);
    let y = top + Math.max(0, (G.bodyBottom - top - blockH) * 0.32);
    bullets.forEach((item, i) => {
      addDiamond(slide, { x: textBox.x, y: y + 10, size: 11 });
      addText(slide, { x: textBox.x + 28, y, w: textBox.w - 28, h: heights[i] }, [
        bulletParagraph(item, size),
      ], { name: `bullet-${i + 1}`, lineSpacing: 1.18 });
      y += heights[i] + gap;
    });
  }
}

/**
 * Image row: 2–6 items, each a picture with an optional year and caption.
 * Used for work timelines, comparison of artefacts, photo walls.
 */
function layoutGallery(sheet, data) {
  const { slide } = sheet;
  sheet.header(data.title);
  const items = (Array.isArray(data.items) ? data.items : [])
    .map((item) => (typeof item === 'string' ? { image: item } : item || {}))
    .filter((item) => str(item.image))
    .slice(0, 6);
  let top = G.bodyTop + 6;
  if (data.lead) {
    const size = fitOneLine(str(data.lead), G.width - 20, [21, 20, 19, 18]);
    addText(slide, { x: G.left, y: top, w: G.width, h: lineBox(size) }, [
      para(str(data.lead), { size, color: MUTED }),
    ], { name: 'gallery-lead' });
    top += lineBox(size) + 8;
  }
  const hasNote = Boolean(str(data.note));
  const noteH = hasNote ? 54 : 0;
  const bottom = G.bodyBottom - noteH - 8;
  const n = Math.max(1, items.length);
  const gap = n >= 5 ? 24 : 32;
  const colW = (G.width - gap * (n - 1)) / n;
  const yearH = items.some((i) => str(i.year)) ? lineBox(22) + 6 : 0;
  const captionH = items.some((i) => str(i.caption)) ? lineBox(17, 2) : 0;
  const tileH = bottom - top - yearH - captionH - 12;
  items.forEach((item, i) => {
    const x = G.left + i * (colW + gap);
    sheet.photo({ x, y: top, w: colW, h: tileH }, { file: item.image, fit: 'contain', alt: str(item.alt) || str(item.caption) }, 'gallery');
    addRule(slide, { x, y: top + tileH + 6, w: colW, h: 2, color: PALETTE.gold, opacity: 0.55, name: `gallery-rule-${i + 1}` });
    if (yearH && str(item.year)) {
      addText(slide, { x, y: top + tileH + 12, w: colW, h: lineBox(22) }, [
        para(str(item.year), { size: 22, bold: true, color: PALETTE.red600 }),
      ], { name: `gallery-year-${i + 1}` });
    }
    if (captionH && str(item.caption)) {
      const size = fitBlock(str(item.caption), colW, captionH - 6, [17, 16, 15, 14]);
      addText(slide, { x, y: top + tileH + 12 + yearH, w: colW, h: captionH }, [
        para(str(item.caption), { size, color: INK }),
      ], { name: `gallery-caption-${i + 1}`, lineSpacing: 1.16 });
    }
  });
  if (hasNote) {
    addText(slide, { x: G.left, y: G.bodyBottom - noteH + 6, w: G.width, h: noteH }, [
      para(str(data.note), { size: 14, color: MUTED }),
    ], { name: 'gallery-note', lineSpacing: 1.15 });
  }
}

/**
 * Evidence page: 2–4 headline numbers over an optional wide original graphic
 * (a report table, a screenshot, a chart supplied by the author).
 */
function layoutEvidence(sheet, data) {
  const { slide } = sheet;
  sheet.header(data.title);
  const numbers = (Array.isArray(data.numbers) ? data.numbers : [])
    .filter((n) => n && (str(n.value) || str(n.label)))
    .slice(0, 4);
  const hasImage = Boolean(data.photo && str(data.photo.file));
  const note = str(data.note);
  let top = G.bodyTop + 8;
  if (numbers.length) {
    const colW = (G.width - 40 * (numbers.length - 1)) / numbers.length;
    const probe = numbers.map((n) => {
      const size = fitBlock(str(n.label), colW, 76, [17, 16, 15, 14]);
      return size;
    });
    const labelH = Math.max(...numbers.map((n, i) => lineBox(probe[i], countLines(str(n.label), colW, probe[i]))));
    const valueH = Math.max(...numbers.map((n) => lineBox(fitOneLine(str(n.value), colW - (str(n.unit) ? 60 : 0), [58, 54, 50, 46, 42]))));
    const rowH = Math.max(hasImage ? 168 : 320, 14 + valueH + labelH + 20);
    numbers.forEach((n, i) => {
      const x = G.left + i * (colW + 40);
      addRule(slide, { x, y: top, w: colW, h: 3, color: PALETTE.red500, name: `kpi-rule-${i + 1}` });
      const value = str(n.value);
      const unit = str(n.unit);
      const valueSize = fitOneLine(value, colW - (unit ? 60 : 0), [58, 54, 50, 46, 42]);
      const valueH = lineBox(valueSize);
      addText(slide, { x, y: top + 14, w: colW, h: valueH }, [{
        runs: [
          run(value, { size: valueSize, bold: true, color: PALETTE.red600 }),
          run(unit ? ` ${unit}` : '', { size: Math.max(18, Math.round(valueSize * 0.36)), color: PALETTE.red700 }),
        ],
      }], { name: `kpi-value-${i + 1}`, anchor: 'top' });
      const label = str(n.label);
      if (label) {
        const size = fitBlock(label, colW, 76, [17, 16, 15, 14]);
        addText(slide, { x, y: top + 14 + valueH, w: colW, h: lineBox(size, countLines(label, colW, size)) }, [
          para(label, { size, color: MUTED }),
        ], { name: `kpi-label-${i + 1}`, lineSpacing: 1.15 });
      }
    });
    top += rowH;
  }
  if (hasImage) {
    const bandTop = top + 18;
    const captionText = str(data.photo.caption);
    const captionH = captionText ? lineBox(13) + 6 : 0;
    const bandH = G.bodyBottom - bandTop - (note ? 64 : 8) - captionH;
    sheet.photo({ x: G.left, y: bandTop, w: G.width, h: bandH }, {
      file: data.photo.file,
      fit: 'contain',
      alt: str(data.photo.alt) || str(data.photo.caption),
    }, 'evidence');
    if (captionText) {
      addText(slide, { x: G.left, y: bandTop + bandH + 4, w: G.width, h: captionH }, [
        para(captionText, { size: 13, color: DIM }),
      ], { name: 'evidence-caption', align: 'right' });
    }
  }
  if (note) {
    addText(slide, { x: G.left, y: G.bodyBottom - 52, w: G.width, h: 52 }, [
      para(note, { size: 15, color: MUTED }),
    ], { name: 'evidence-note', lineSpacing: 1.18 });
  }
}

function layoutClosing(sheet, data) {
  const { slide } = sheet;
  sheet.logo({ x: 860, y: 196, w: 200, h: 42 });
  addRule(slide, { x: 860, y: 300, w: 200, h: 4, color: PALETTE.gold, name: 'closing-tick' });
  sheet.title('closing', { x: G.left, y: 340, w: G.width, h: 250 }, data.title, {
    sizes: [52, 48, 44, 40],
    color: PALETTE.navy,
    align: 'center',
    anchor: 'top',
    maxHeight: 230,
  });
  if (data.subtitle) {
    const size = fitOneLine(data.subtitle, 1240, [24, 23, 22, 21, 20, 19, 18]);
    addText(slide, { x: 340, y: 620, w: 1240, h: lineBox(size) }, [
      para(data.subtitle, { size, color: MUTED }),
    ], { name: 'closing-subtitle', align: 'center', lineSpacing: 1.1 });
  }
  addRule(slide, { x: 895, y: 742, w: 130, h: 3, color: PALETTE.red500, name: 'closing-rule' });
  const presenter = data.presenter || (sheet.env.meta && sheet.env.meta.author) || '';
  if (presenter) {
    addText(slide, { x: 460, y: 762, w: 1000, h: 60 }, [
      para(presenter, { size: 20, color: PALETTE.navy }),
    ], { name: 'closing-presenter', align: 'center' });
  }
}

function layoutComponent(sheet, data) {
  // The component's own shapes are imported by the build core before this runs.
  const spot = data.illustration ? illustrationBox('component') : null;
  sheet.header(data.title, spot ? { maxWidth: spot.x - G.left - 40 } : {});
  if (spot) sheet.illustration(spot, data, 'highlight');
}

export const RENDERERS = Object.freeze({
  cover: layoutCover,
  agenda: layoutAgenda,
  section: layoutSection,
  bullets: layoutBullets,
  highlight: layoutHighlight,
  'image-text': layoutImageText,
  gallery: layoutGallery,
  evidence: layoutEvidence,
  closing: layoutClosing,
  component: layoutComponent,
  'component-title-zone': layoutComponent,
});

/** Draw `data` with the named layout on an already positioned sheet. */
export function drawLayout(kind, sheet, data) {
  const renderer = RENDERERS[kind];
  if (!renderer) throw new Error(`unknown layout: ${kind}`);
  renderer(sheet, data);
}

/** Content-area capacity per layout, used for authoring warnings. */
export const CAPACITY = Object.freeze({
  agenda: { min: 3, max: 7, field: 'items' },
  bullets: { min: 2, max: 6, field: 'bullets' },
  gallery: { min: 2, max: 6, field: 'items' },
});
