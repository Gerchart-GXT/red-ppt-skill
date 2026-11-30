/**
 * Static QA checks for a loaded presentation.
 *
 * Every check returns findings of the shape `{ severity, code, slide, shape, message }`
 * where `slide` is a 1-based slide number (or `null` for deck-wide findings) and
 * `shape` is the shape name (or `null`). `scripts/qa.mjs` prints them and turns
 * errors into a non-zero exit code; `scripts/build.mjs` reuses `runChecks` to
 * report the same issues right after building.
 *
 * Codes (severity):
 *   pres.invalid         error  validatePresentation() reported a package problem
 *   shape.off-canvas     error  a shape (group children included, rotation aware) leaves the canvas
 *   shape.outside-safe   warn   a shape crosses the 110/110/90/70 px safe area
 *   text.overflow        warn   text escapes its box; error past the spill threshold
 *   text.overlap         warn   two text bodies cover >25% of the smaller box
 *   text.sample          warn   leftover sample/placeholder wording (error with strictSamples)
 *   font.small           warn   a run is below 11 pt
 *   font.too-small       error  a run is below 9 pt
 *   font.family          warn   a run uses a family that is neither Microsoft YaHei nor a theme font
 *   picture.no-alt       warn   a picture carries no alt text
 *   slot.empty           info   a `slot:*` shape was left without text
 *   slide.dense          warn   more than 450 characters on one slide
 *
 * Distances in messages are design px (1920x1080 space). The preview renderer
 * measures text at 96 dpi, so its px are divided by 1.5 before comparing.
 *
 * The geometry pass reads the slide XML directly instead of the shape handles:
 * `getSlideShapes` returns group children flattened without their group, so a
 * handle carries its own `<a:xfrm>` in the *group's* coordinate system and the
 * API exposes no parent link. Walking `<p:spTree>` keeps the parent/child
 * relationship, the paint order and the raw transforms, which is what the
 * canvas / safe-area / overlap checks need.
 */
import fs from 'node:fs';
import path from 'node:path';
import * as K from '@office-kit/pptx';
import { auditTextLayout, buildFontkitMeasurer } from '@office-kit/pptx-preview/node';
import { DOMParser } from '@xmldom/xmldom';
import { CANVAS, FONTS_DIR, SAFE } from './palette.mjs';

const EMU_PER_PX = 6350;

/** Slide canvas in EMU (the OOXML value of the 1920x1080 design space). */
export const CANVAS_EMU = Object.freeze({ w: CANVAS.w * EMU_PER_PX, h: CANVAS.h * EMU_PER_PX });
/** Content safe area in EMU (inside the lacquer frame, above the footer rule). */
export const SAFE_EMU = Object.freeze({
  left: SAFE.left * EMU_PER_PX,
  top: SAFE.top * EMU_PER_PX,
  right: SAFE.right * EMU_PER_PX,
  bottom: SAFE.bottom * EMU_PER_PX,
});

/** Default thresholds, all overridable through `runChecks`' options. */
export const DEFAULTS = Object.freeze({
  /** Text overflow at or below this many design px is measurement noise. */
  tolerancePx: 3,
  /** Overflow past this many px (about half a body line) is an error, not a warning. */
  overflowErrorPx: 18,
  /** Ink past the shape's own edge by more than this is an error. */
  spillErrorPx: 6,
  /** Overlap counts when the intersection-over-union exceeds this fraction (CJK boxes carry padding). */
  overlapRatio: 0.25,
  /** More characters than this on one slide reads as a wall of text. */
  maxCharsPerSlide: 450,
  /** Body text floor stated in references/CONTRACT.md. */
  minFontPt: 11,
  /** Hard floor: below this the deck is unreadable on a projector. */
  errorFontPt: 9,
  /** Families the skill writes into its decks. Theme fonts are allowed on top. */
  allowedFonts: ['Microsoft YaHei'],
  /** Leftover sample text is a warning unless the caller asks for errors. */
  strictSamples: false,
});

/** Placeholder wording that must never reach a finished deck. */
export const PLACEHOLDER_PATTERNS = Object.freeze([/示例/, /点击此处/, /Lorem/i, /XXX/, /配图占位/]);

// ---------------------------------------------------------------------------
// affine helpers — 2x3 matrices as { a, b, c, d, e, f }
// ---------------------------------------------------------------------------

const IDENTITY = Object.freeze({ a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 });

function multiply(m, n) {
  return {
    a: m.a * n.a + m.c * n.b,
    b: m.b * n.a + m.d * n.b,
    c: m.a * n.c + m.c * n.d,
    d: m.b * n.c + m.d * n.d,
    e: m.a * n.e + m.c * n.f + m.e,
    f: m.b * n.e + m.d * n.f + m.f,
  };
}

const translate = (x, y) => ({ a: 1, b: 0, c: 0, d: 1, e: x, f: y });
const scaleBy = (sx, sy) => ({ a: sx, b: 0, c: 0, d: sy, e: 0, f: 0 });

function rotateBy(deg) {
  const r = (deg * Math.PI) / 180;
  const cos = Math.cos(r);
  const sin = Math.sin(r);
  return { a: cos, b: sin, c: -sin, d: cos, e: 0, f: 0 };
}

const applyPoint = (m, x, y) => ({ x: m.a * x + m.c * y + m.e, y: m.b * x + m.d * y + m.f });

/** Visual (rotated, flipped) axis-aligned bounds of a box mapped through `parent`. */
function boxRect(box, rot, flipH, flipV, parent = IDENTITY) {
  const cx = box.x + box.w / 2;
  const cy = box.y + box.h / 2;
  let local = translate(cx, cy);
  if (rot) local = multiply(local, rotateBy(rot));
  if (flipH || flipV) local = multiply(local, scaleBy(flipH ? -1 : 1, flipV ? -1 : 1));
  local = multiply(local, translate(-cx, -cy));
  const m = multiply(parent, local);
  const corners = [
    applyPoint(m, box.x, box.y),
    applyPoint(m, box.x + box.w, box.y),
    applyPoint(m, box.x, box.y + box.h),
    applyPoint(m, box.x + box.w, box.y + box.h),
  ];
  return {
    x0: Math.min(...corners.map((p) => p.x)),
    y0: Math.min(...corners.map((p) => p.y)),
    x1: Math.max(...corners.map((p) => p.x)),
    y1: Math.max(...corners.map((p) => p.y)),
  };
}

/** Maps a group's child coordinate system onto the slide, rotation included. */
function groupMatrix(outer, inner, rot, flipH, flipV) {
  const sx = inner.w ? outer.w / inner.w : 1;
  const sy = inner.h ? outer.h / inner.h : 1;
  const projection = {
    a: sx,
    b: 0,
    c: 0,
    d: sy,
    e: outer.x - inner.x * sx,
    f: outer.y - inner.y * sy,
  };
  const cx = outer.x + outer.w / 2;
  const cy = outer.y + outer.h / 2;
  let rotate = translate(cx, cy);
  if (rot) rotate = multiply(rotate, rotateBy(rot));
  if (flipH || flipV) rotate = multiply(rotate, scaleBy(flipH ? -1 : 1, flipV ? -1 : 1));
  return multiply(multiply(rotate, translate(-cx, -cy)), projection);
}

// ---------------------------------------------------------------------------
// shape tree from slide XML
// ---------------------------------------------------------------------------

const SHAPE_TAGS = new Set(['p:sp', 'p:pic', 'p:cxnSp', 'p:graphicFrame', 'p:grpSp']);

function childElements(node, ...names) {
  const out = [];
  for (let n = node.firstChild; n; n = n.nextSibling) {
    if (n.nodeType === 1 && (names.length === 0 || names.includes(n.nodeName))) out.push(n);
  }
  return out;
}

function firstDescendant(node, name) {
  return node.getElementsByTagName(name)[0] ?? null;
}

function xfrmOf(element, tag) {
  if (tag === 'p:graphicFrame') {
    return childElements(element, 'p:xfrm')[0] ?? childElements(element, 'a:xfrm')[0] ?? null;
  }
  const holderName = tag === 'p:grpSp' ? 'p:grpSpPr' : 'p:spPr';
  const holder = childElements(element, holderName)[0];
  return holder ? childElements(holder, 'a:xfrm')[0] ?? null : null;
}

function readNumber(node, name, fallback = 0) {
  const raw = node.getAttribute(name);
  const value = raw === null ? NaN : Number(raw);
  return Number.isFinite(value) ? value : fallback;
}

/** A shape that paints its own fill acts as a container for text drawn on top. */
function hasOwnFill(element, tag) {
  if (tag === 'p:pic') return true;
  const holder = childElements(element, 'p:spPr')[0];
  if (!holder) return false;
  return childElements(holder, 'a:solidFill', 'a:gradFill', 'a:pattFill', 'a:blipFill').length > 0;
}

/** A loose text box (\`txBox="1"\`), as opposed to an autoshape with a text body. */
function isTextBox(element, tag) {
  if (tag !== 'p:sp') return false;
  const nv = childElements(element, 'p:nvSpPr')[0];
  const props = nv ? childElements(nv, 'p:cNvSpPr')[0] : null;
  return props?.getAttribute('txBox') === '1';
}

function shapeText(element) {
  const parts = [];
  for (const t of element.getElementsByTagName('a:t')) parts.push(t.textContent ?? '');
  return parts.join('');
}

function frameBox(xfrm) {
  const off = childElements(xfrm, 'a:off')[0];
  const ext = childElements(xfrm, 'a:ext')[0];
  if (!off || !ext) return null;
  return { x: readNumber(off, 'x'), y: readNumber(off, 'y'), w: readNumber(ext, 'cx'), h: readNumber(ext, 'cy') };
}

/**
 * Every shape on the slide in paint order, with its visual bounds projected onto
 * the slide. Group children keep their parent, so callers can skip containment
 * and decoration pairs.
 *
 * @returns {Array<{name:string, id:number, kind:string, depth:number,
 *   parent:object|null, z:number, hidden:boolean, box:object|null,
 *   rect:{x0:number,y0:number,x1:number,y1:number}|null, rot:number,
 *   text:string, filled:boolean, isGroup:boolean}>}
 */
export function readSlideShapes(slide) {
  const doc = new DOMParser().parseFromString(K.getSlideXmlString(slide), 'text/xml');
  const tree = doc.getElementsByTagName('p:spTree')[0];
  const out = [];
  if (!tree) return out;
  let z = 0;

  const walk = (container, parentMatrix, depth, parent) => {
    for (const element of childElements(container)) {
      const tag = element.nodeName;
      if (!SHAPE_TAGS.has(tag)) continue;
      const cnv = firstDescendant(element, 'p:cNvPr');
      const name = cnv?.getAttribute('name') ?? '';
      const id = cnv ? readNumber(cnv, 'id', 0) : 0;
      const isGroup = tag === 'p:grpSp';
      const xfrm = xfrmOf(element, tag);
      const box = xfrm ? frameBox(xfrm) : null;
      const rot = xfrm ? readNumber(xfrm, 'rot') / 60000 : 0;
      const flipH = xfrm?.getAttribute('flipH') === '1';
      const flipV = xfrm?.getAttribute('flipV') === '1';
      const entry = {
        name,
        id,
        kind: tag.slice(2),
        depth,
        parent,
        z: z++,
        hidden: cnv?.getAttribute('hidden') === '1',
        box,
        rot,
        rect: box ? boxRect(box, rot, flipH, flipV, parentMatrix) : null,
        text: isGroup ? '' : shapeText(element),
        filled: isGroup ? false : hasOwnFill(element, tag),
        textBox: isTextBox(element, tag),
        isGroup,
      };
      out.push(entry);
      if (isGroup && xfrm) {
        const outer = frameBox(xfrm);
        const chOff = childElements(xfrm, 'a:chOff')[0];
        const chExt = childElements(xfrm, 'a:chExt')[0];
        const inner =
          chOff && chExt
            ? { x: readNumber(chOff, 'x'), y: readNumber(chOff, 'y'), w: readNumber(chExt, 'cx'), h: readNumber(chExt, 'cy') }
            : null;
        const matrix = outer && inner ? multiply(parentMatrix, groupMatrix(outer, inner, rot, flipH, flipV)) : parentMatrix;
        walk(element, matrix, depth + 1, entry);
      } else if (isGroup) {
        walk(element, parentMatrix, depth + 1, entry);
      }
    }
  };

  walk(tree, IDENTITY, 0, null);
  return out;
}

// ---------------------------------------------------------------------------
// helpers
// ---------------------------------------------------------------------------

const px = (emu) => emu / EMU_PER_PX;
/** The preview renderer measures in 96 dpi CSS px; the design space is 144 dpi. */
const AUDIT_PX_PER_DESIGN_PX = 9525 / EMU_PER_PX;
const designPx = (value) => value / AUDIT_PX_PER_DESIGN_PX;
const round1 = (value) => Math.round(value * 10) / 10;
const normalize = (text) => text.replace(/[\s\u3000]+/g, ' ').trim();
const isHiddenEntry = (entry) => entry.hidden;

function intersects(a, b) {
  const x0 = Math.max(a.x0, b.x0);
  const y0 = Math.max(a.y0, b.y0);
  const x1 = Math.min(a.x1, b.x1);
  const y1 = Math.min(a.y1, b.y1);
  if (x1 <= x0 || y1 <= y0) return 0;
  return (x1 - x0) * (y1 - y0);
}

const area = (r) => Math.max(0, r.x1 - r.x0) * Math.max(0, r.y1 - r.y0);

/** True when `child` sits somewhere below `ancestor` in the group tree. */
function isDescendantOf(child, ancestor) {
  for (let p = child.parent; p; p = p.parent) if (p === ancestor) return true;
  return false;
}

/**
 * Full-bleed decorative geometry: a picture or band that covers the canvas, or a
 * shape spanning the whole width/height while touching both opposite edges.
 * Those are the background plate and the footer bar, which legitimately live
 * outside the safe area.
 */
function isFullBleed(entry) {
  const r = entry.rect;
  if (!r) return false;
  const canvasArea = CANVAS_EMU.w * CANVAS_EMU.h;
  const edge = 2 * EMU_PER_PX; // 2 px of slack
  if (entry.kind === 'pic' && area(r) >= 0.85 * canvasArea) return true;
  const spansWidth = r.x0 <= edge && r.x1 >= CANVAS_EMU.w - edge;
  const spansHeight = r.y0 <= edge && r.y1 >= CANVAS_EMU.h - edge;
  return spansWidth || spansHeight;
}

/** Thin decorative rules (title rule, separators) may cross the safe margin. */
function isHairline(entry) {
  const r = entry.rect;
  if (!r) return false;
  return r.x1 - r.x0 <= 3 * EMU_PER_PX || r.y1 - r.y0 <= 3 * EMU_PER_PX;
}

export function manifestSamples(manifest) {
  const samples = new Map();
  for (const component of manifest?.components ?? []) {
    for (const slot of component.slots ?? []) {
      if (slot?.type !== 'text' || typeof slot.sample !== 'string') continue;
      const text = normalize(slot.sample);
      // Short samples ("0", "万次") are also legitimate deck text; only
      // distinctive wording can identify a leftover.
      if (text.length < 4 || /^[\s\d.,%+\-—/:]+$/u.test(text)) continue;
      if (!samples.has(text)) samples.set(text, `${component.id}/${slot.key}`);
    }
  }
  return samples;
}

function fontMeasurer(pres, allowedFamilies) {
  const families = new Set([...allowedFamilies, 'Microsoft YaHei', '微软雅黑']);
  const theme = K.getPresentationFonts(pres);
  if (theme) for (const value of Object.values(theme)) if (value) families.add(value);
  const regular = path.join(FONTS_DIR, 'NotoSansSC-Regular.otf');
  const bold = path.join(FONTS_DIR, 'NotoSansSC-Bold.otf');
  const fonts = [];
  for (const family of families) {
    fonts.push({ family, source: regular });
    fonts.push({ family, source: bold, bold: true });
  }
  return buildFontkitMeasurer({ fonts });
}

// ---------------------------------------------------------------------------
// checks
// ---------------------------------------------------------------------------

/**
 * Runs every check and returns `{ findings, stats }`. Findings of severity
 * `error` should fail the build; `warn` is advisory; `info` is a report line
 * (`slot.empty` and the deck summary).
 *
 * @param {import('@office-kit/pptx').PresentationData} pres
 * @param {object} [opts] see {@link DEFAULTS}; plus
 *   `manifest` (parsed manifest.json), `measureText` (prebuilt text measurer),
 *   `skipAudit` (drop the text-layout audit, e.g. in unit tests).
 */
export function runChecks(pres, opts = {}) {
  const o = { ...DEFAULTS, ...opts };
  if (typeof o.manifest === 'string') o.manifest = JSON.parse(fs.readFileSync(o.manifest, 'utf8'));
  const findings = [];
  const add = (severity, code, slide, shape, message) => findings.push({ severity, code, slide, shape, message });

  const slides = K.getSlides(pres);
  const samples = manifestSamples(o.manifest);
  const allowedFonts = new Set(o.allowedFonts.map((f) => f.trim().toLowerCase()));
  const themeFonts = K.getPresentationFonts(pres);
  if (themeFonts) for (const value of Object.values(themeFonts)) if (value) allowedFonts.add(value.trim().toLowerCase());

  const perSlide = [];
  const hiddenShapes = new Set();
  let shapeCount = 0;
  let notesSlides = 0;
  let charTotal = 0;

  // (1) package validity ----------------------------------------------------
  for (const issue of K.validatePresentation(pres)) {
    add(issue.severity === 'warning' ? 'warn' : 'error', 'pres.invalid', null, issue.partName ?? null,
      issue.partName ? `${issue.partName}: ${issue.message}` : issue.message);
  }

  // (2) canvas / safe area, (4) overlap, (5) samples, (8) slots, (9) density --
  for (const [index, slide] of slides.entries()) {
    const number = index + 1;
    const shapes = readSlideShapes(slide);
    // Placeholders may inherit their box from layout/master; resolve those
    // through office-kit. `getSlideShapes` flattens groups in the same order,
    // so a length check is all it takes to pair the two walks.
    const handles = K.getSlideShapes(slide);
    if (handles.length === shapes.length) {
      for (const [i, entry] of shapes.entries()) {
        if (entry.box) continue;
        const bounds = K.getShapeBoundsResolved(pres, handles[i]);
        if (bounds) entry.rect = boxRect(bounds, entry.rot, false, false);
      }
    }
    for (const entry of shapes) if (entry.hidden) hiddenShapes.add(`${number}|${entry.name}`);
    const entries = shapes.filter((entry) => !isHiddenEntry(entry));
    shapeCount += entries.length;
    const notes = K.hasSlideNotes(slide);
    if (notes) notesSlides++;
    let chars = 0;

    for (const entry of entries) {
      chars += normalize(entry.text).length;

      const r = entry.rect;
      if (r && (r.x1 - r.x0 > 0 || r.y1 - r.y0 > 0)) {
        const canvasBreach = worstBreach(r, { x0: 0, y0: 0, x1: CANVAS_EMU.w, y1: CANVAS_EMU.h });
        if (canvasBreach && canvasBreach.amount > EMU_PER_PX / 2) {
          add('error', 'shape.off-canvas', number, entry.name,
            `extends ${round1(px(canvasBreach.amount))} px past the ${canvasBreach.side} canvas edge`);
        } else if (!isFullBleed(entry) && !isHairline(entry) && !entry.name.startsWith('footer-')) {
          const safeBreach = worstBreach(r, {
            x0: SAFE_EMU.left,
            y0: SAFE_EMU.top,
            x1: CANVAS_EMU.w - SAFE_EMU.right,
            y1: CANVAS_EMU.h - SAFE_EMU.bottom,
          });
          if (safeBreach && safeBreach.amount > EMU_PER_PX / 2) {
            add('warn', 'shape.outside-safe', number, entry.name,
              `crosses the safe area by ${round1(px(safeBreach.amount))} px (${safeBreach.side})`);
          }
        }
      }

      const text = normalize(entry.text);
      if (text.length > 0 && !entry.name.startsWith('img:') && !entry.name.startsWith('img-label:')) {
        const pattern = PLACEHOLDER_PATTERNS.find((re) => re.test(text));
        const sampleOwner = samples.get(text);
        if (pattern || sampleOwner) {
          const severity = o.strictSamples ? 'error' : 'warn';
          const why = sampleOwner ? `matches component slot sample ${sampleOwner}` : 'placeholder text';
          add(severity, 'text.sample', number, entry.name, `leftover ${why}: “${text.slice(0, 40)}”`);
        }
      }
      if (!entry.isGroup && entry.name.startsWith('slot:') && text.length === 0) {
        add('info', 'slot.empty', number, entry.name, 'component slot left empty');
      }
    }

    if (chars > o.maxCharsPerSlide) {
      add('warn', 'slide.dense', number, null, `${chars} characters of text (limit ${o.maxCharsPerSlide})`);
    }

    // overlapping text-bearing shapes
    const textEntries = entries.filter((e) => !e.isGroup && normalize(e.text).length > 0 && e.rect && area(e.rect) > 0);
    for (let i = 0; i < textEntries.length; i++) {
      for (let j = i + 1; j < textEntries.length; j++) {
        const a = textEntries[i];
        const b = textEntries[j];
        if (isDescendantOf(a, b) || isDescendantOf(b, a)) continue;
        // A card and the label drawn on it are not a collision: only shapes of
        // the same kind (both plain labels, or both blocks) are compared.
        if (a.filled !== b.filled || a.textBox !== b.textBox) continue;
        const shared = intersects(a.rect, b.rect);
        if (shared <= 0) continue;
        const union = area(a.rect) + area(b.rect) - shared;
        const ratio = union > 0 ? shared / union : 0;
        if (ratio <= o.overlapRatio) continue;
        // A big, short-text shape behind a smaller one is an intentional backdrop.
        const big = area(a.rect) >= area(b.rect) ? a : b;
        const small = big === a ? b : a;
        if (normalize(big.text).length <= 4 && area(big.rect) >= 4 * area(small.rect)) continue;
        add('warn', 'text.overlap', number, b.name,
          `overlaps “${a.name}” on ${Math.round(ratio * 100)}% of its box`);
      }
    }

    perSlide.push({ slide: number, shapes: entries.length, chars, notes });
    charTotal += chars;
  }

  // (3) text overflow -------------------------------------------------------
  if (!o.skipAudit) {
    const measureText = o.measureText ?? fontMeasurer(pres, o.allowedFonts);
    const issues = auditTextLayout(pres, { measureText, tolerancePx: o.tolerancePx * AUDIT_PX_PER_DESIGN_PX });
    const byShape = new Map();
    for (const issue of issues) {
      if (issue.kind !== 'overflow-x' && issue.kind !== 'overflow-y') continue;
      const overflow = designPx(issue.overflowPx);
      if (overflow <= o.tolerancePx) continue;
      if (hiddenShapes.has(`${issue.slideIndex + 1}|${issue.shapeName}`)) continue;
      const key = `${issue.slideIndex}|${issue.shapeName ?? ''}`;
      const current = byShape.get(key);
      if (!current || overflow > current.overflow) {
        byShape.set(key, { ...issue, overflow, spill: designPx(issue.shapeOverflowPx), axes: new Set([issue.kind === 'overflow-x' ? 'x' : 'y']) });
      } else {
        current.axes.add(issue.kind === 'overflow-x' ? 'x' : 'y');
        current.spill = Math.max(current.spill, designPx(issue.shapeOverflowPx));
        current.approximate = current.approximate || issue.approximate;
      }
    }
    for (const issue of byShape.values()) {
      const spills = issue.spill > o.spillErrorPx;
      const severity = spills || issue.overflow > o.overflowErrorPx ? 'error' : 'warn';
      const axes = [...issue.axes].join('+');
      add(severity, 'text.overflow', issue.slideIndex + 1, issue.shapeName ?? null,
        `text overflows ${axes} by ${round1(issue.overflow)} px` +
          (spills ? ` (${round1(issue.spill)} px outside the shape)` : '') +
          (issue.approximate ? ' [approximate metrics]' : ''));
    }
  }

  // (6) fonts, (7) alt text -------------------------------------------------
  for (const [index, slide] of slides.entries()) {
    for (const shape of K.getSlideShapes(slide)) {
      if (K.isShapeHidden(shape)) continue;
      const name = K.getShapeName(shape);
      if (K.getShapeKind(shape) === 'picture') {
        const alt = (K.getShapeDescription(shape) ?? '').trim();
        if (!alt) add('warn', 'picture.no-alt', index + 1, name, 'picture has no alt text');
      }
      if (!K.getShapeText(shape).trim()) continue;
      let paragraphs = 0;
      try {
        paragraphs = K.getShapeParagraphCount(shape);
      } catch {
        continue;
      }
      for (let pIndex = 0; pIndex < paragraphs; pIndex++) {
        let runs = 0;
        try {
          runs = K.getShapeRunCount(shape, pIndex);
        } catch {
          continue;
        }
        for (let rIndex = 0; rIndex < runs; rIndex++) {
          const text = K.getShapeRunText(shape, pIndex, rIndex);
          if (!text.trim()) continue;
          let format;
          try {
            format = K.getShapeRunFormatEffective(pres, shape, pIndex, rIndex);
          } catch {
            continue;
          }
          const size = typeof format?.size === 'number' ? format.size : null;
          if (size !== null && size < o.errorFontPt) {
            add('error', 'font.too-small', index + 1, name, `${ratio(size)} pt is below the ${o.errorFontPt} pt floor: “${text.trim().slice(0, 16)}”`);
          } else if (size !== null && size < o.minFontPt) {
            add('warn', 'font.small', index + 1, name, `${ratio(size)} pt is below the ${o.minFontPt} pt body minimum`);
          }
          for (const family of [format?.font, format?.fontEastAsian]) {
            if (typeof family !== 'string') continue;
            const key = family.trim().toLowerCase();
            if (!key || key.startsWith('+')) continue;
            if (!allowedFonts.has(key)) {
              add('warn', 'font.family', index + 1, name, `font “${family}” is not Microsoft YaHei or a theme font`);
              break;
            }
          }
        }
      }
    }
  }

  // (10) deck summary -------------------------------------------------------
  // Cloned shapes and repeated runs produce byte-identical lines; report once.
  const unique = [];
  const seen = new Set();
  for (const finding of findings) {
    const key = `${finding.severity}|${finding.code}|${finding.slide}|${finding.shape}|${finding.message}`;
    if (seen.has(key)) continue;
    seen.add(key);
    unique.push(finding);
  }
  findings.length = 0;
  findings.push(...unique);

  const counts = { error: 0, warn: 0, info: 0 };
  const codes = {};
  for (const finding of findings) {
    counts[finding.severity]++;
    codes[finding.code] = (codes[finding.code] ?? 0) + 1;
  }
  const stats = {
    slides: slides.length,
    notesSlides,
    shapes: shapeCount,
    chars: charTotal,
    perSlide,
    counts,
    codes,
  };
  return { findings, stats };
}

const ratio = (size) => (Number.isInteger(size) ? String(size) : String(Math.round(size * 10) / 10));

/** The frame edge a rect sticks out of the most, in EMU; null when it fits. */
function worstBreach(rect, frame) {
  const breaches = [
    { side: 'left', amount: frame.x0 - rect.x0 },
    { side: 'right', amount: rect.x1 - frame.x1 },
    { side: 'top', amount: frame.y0 - rect.y0 },
    { side: 'bottom', amount: rect.y1 - frame.y1 },
  ].filter((breach) => breach.amount > 0);
  if (breaches.length === 0) return null;
  return breaches.sort((a, b) => b.amount - a.amount)[0];
}

/** Convenience for callers that only care whether anything should fail a build. */
export function hasErrors(findings) {
  return findings.some((finding) => finding.severity === 'error');
}
