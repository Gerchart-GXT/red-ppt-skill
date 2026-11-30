/**
 * Deck assembly: content.json -> pptx.
 *
 * Responsibilities, in order:
 *   - validate the content document (schema + layout capacity)
 *   - render one background plate per distinct (preset, motifs, ribbon) combo
 *   - pre-render art titles and processed illustrations (rendering is async,
 *     drawing is not)
 *   - import component slides and fill their `slot:<key>` shapes / charts
 *   - draw native layouts, notes, document properties
 *   - save, share identical media, validate the package
 *
 * Nothing here writes theme-specific copy: all wording comes from content.json.
 */
import crypto from 'node:crypto';
import fs from 'node:fs';
import fsp from 'node:fs/promises';
import path from 'node:path';
import { spawnSync } from 'node:child_process';
import * as K from '@office-kit/pptx';
import { loadPresentationFile, savePresentationToFile } from '@office-kit/pptx/node';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import sharp from 'sharp';
import { PALETTE, CANVAS, px2emu as px } from './palette.mjs';
import { renderBackground, listMotifs } from './background.mjs';
import { renderArtText, STYLES as ART_STYLES } from './arttext.mjs';
import { buildPrompt, processIllustration } from './illustration.mjs';
import { ensureBaseTemplate, blankLayout } from './base-template.mjs';
import { COMPONENTS_PPTX, getComponent, loadManifest } from './components.mjs';
import {
  CAPACITY,
  LAYOUTS,
  DIM,
  Sheet,
  addText,
  drawLayout,
  illustrationBox,
  para,
} from './layouts.mjs';

const FONT = 'Microsoft YaHei';
const ILLUSTRATION_ROLES = ['cover', 'section', 'highlight', 'calligraphy'];
const ROLE_TREATMENT = { cover: 'duotone', section: 'key-white', highlight: 'key-white', calligraphy: 'ink' };
const ROLE_TINT = { cover: PALETTE.red700, calligraphy: PALETTE.red600, section: null, highlight: null };
const IMAGE_EXT = ['.png', '.jpg', '.jpeg', '.webp'];
const DEFAULT_LAYOUT_ROLE = { cover: 'cover', section: 'section', 'image-text': 'highlight', highlight: 'highlight', component: 'highlight' };

/** A build that cannot continue; carries every issue found so far. */
export class BuildError extends Error {
  constructor(message, issues = []) {
    super(message);
    this.name = 'BuildError';
    this.issues = issues;
  }
}

/* ---------------------------------------------------------------- */
/* Validation                                                        */
/* ---------------------------------------------------------------- */

function isObject(v) {
  return Boolean(v) && typeof v === 'object' && !Array.isArray(v);
}

function str(v) {
  return typeof v === 'string' ? v : '';
}

/**
 * Validate a content document.
 * @param {object} content
 * @param {{manifest?: object}} [ctx]
 * @returns {Array<{level:'error'|'warning', slide:number|null, code:string, message:string}>}
 */
export function validateContent(content, { manifest } = {}) {
  const issues = [];
  const add = (level, slide, code, message) => issues.push({ level, slide, code, message });

  if (!isObject(content)) {
    add('error', null, 'content-not-object', 'content.json must be a JSON object');
    return issues;
  }
  const meta = content.meta;
  if (meta !== undefined && !isObject(meta)) add('error', null, 'meta-not-object', 'meta must be an object');
  if (!Array.isArray(content.slides) || content.slides.length === 0) {
    add('error', null, 'no-slides', 'content.json needs a non-empty "slides" array');
    return issues;
  }

  const m = isObject(meta) ? meta : {};
  if (m.background !== undefined && !['balanced', 'minimal'].includes(m.background)) {
    add('warning', null, 'background-preset', `meta.background "${m.background}" is not balanced|minimal; rendering as balanced`);
  }
  if (m.artTextStyle !== undefined && !ART_STYLES[m.artTextStyle]) {
    add('warning', null, 'art-style', `meta.artTextStyle "${m.artTextStyle}" is unknown; using brush-red`);
  }
  if (Array.isArray(m.motifs)) {
    const known = new Set(listMotifs().map((x) => x.id));
    for (const motif of m.motifs) {
      const id = typeof motif === 'string' ? motif : motif && motif.id;
      if (id && !known.has(id)) add('warning', null, 'motif-unknown', `meta.motifs entry "${id}" has no svg in assets/motifs`);
    }
  }

  const seenIds = new Set();
  content.slides.forEach((slide, i) => {
    const at = i + 1;
    if (!isObject(slide)) {
      add('error', at, 'slide-not-object', `slide ${at} must be an object`);
      return;
    }
    const layout = str(slide.layout);
    if (!LAYOUTS.includes(layout)) {
      add('error', at, 'layout-unknown', `slide ${at}: unknown layout "${layout}" (have ${LAYOUTS.join(', ')})`);
      return;
    }
    const isComponent = layout === 'component' || layout === 'component-title-zone';
    if (!str(slide.title) && !isComponent) {
      add('error', at, 'title-missing', `slide ${at} (${layout}): "title" is required`);
    }
    if (slide.artTitle && !['cover', 'section', 'closing'].includes(layout)) {
      add('warning', at, 'art-title-layout', `slide ${at}: artTitle only applies to cover/section/closing; using native text`);
    }
    if (slide.notes !== undefined && typeof slide.notes !== 'string') {
      add('error', at, 'notes-not-string', `slide ${at}: "notes" must be a string`);
    }

    const capacity = CAPACITY[layout];
    if (capacity) {
      const items = slide[capacity.field];
      if (!Array.isArray(items)) {
        add('error', at, 'items-missing', `slide ${at} (${layout}): "${capacity.field}" must be an array`);
      } else if (items.length < capacity.min || items.length > capacity.max) {
        add('warning', at, 'capacity', `slide ${at} (${layout}): ${items.length} ${capacity.field}; the layout is designed for ${capacity.min}–${capacity.max}`);
      }
    }
    if (layout === 'agenda' && Array.isArray(slide.items)) {
      slide.items.forEach((item, k) => {
        if (!isObject(item) && typeof item !== 'string') {
          add('error', at, 'agenda-item', `slide ${at}: items[${k}] must be an object or string`);
        }
      });
    }
    if (layout === 'bullets' && Array.isArray(slide.bullets) && slide.bullets.length === 0) {
      add('error', at, 'bullets-empty', `slide ${at}: "bullets" is empty`);
    }
    if (layout === 'highlight' && !str(slide.statement)) {
      add('error', at, 'statement-missing', `slide ${at} (highlight): "statement" is required`);
    }
    if (layout === 'image-text' && !str(slide.body) && !(Array.isArray(slide.bullets) && slide.bullets.length)) {
      add('error', at, 'body-missing', `slide ${at} (image-text): needs "body" or "bullets"`);
    }
    if (layout === 'evidence' && !(Array.isArray(slide.numbers) && slide.numbers.length) && !(slide.photo && str(slide.photo.file))) {
      add('warning', at, 'evidence-empty', `slide ${at} (evidence): give "numbers" and/or a "photo" band`);
    }
    if (layout === 'gallery' && Array.isArray(slide.items)) {
      slide.items.forEach((item, k) => {
        if (!isObject(item) || !str(item.image)) {
          add('error', at, 'gallery-item', `slide ${at}: items[${k}] needs an "image" path`);
        }
      });
    }
    if (slide.photo !== undefined) {
      if (!isObject(slide.photo) || !str(slide.photo.file)) add('error', at, 'photo-file', `slide ${at}: "photo.file" is required`);
    }
    if (slide.video !== undefined) {
      if (!isObject(slide.video) || !str(slide.video.file)) add('error', at, 'video-file', `slide ${at}: "video.file" is required`);
      else if (!['image-text', 'highlight'].includes(layout)) {
        add('warning', at, 'video-layout', `slide ${at}: video is drawn by image-text; "${layout}" ignores it`);
      }
    }
    if (layout === 'cover' && slide.points !== undefined && !Array.isArray(slide.points)) {
      add('error', at, 'cover-points', `slide ${at} (cover): "points" must be an array`);
    }

    if (isComponent) {
      const id = str(slide.component);
      if (!id) {
        add('error', at, 'component-missing', `slide ${at}: "component" id is required`);
      } else if (manifest && !manifest.byId.has(id)) {
        add('error', at, 'component-unknown', `slide ${at}: unknown component "${id}"`);
      }
      if (slide.slots !== undefined && !isObject(slide.slots)) {
        add('error', at, 'slots-not-object', `slide ${at}: "slots" must be an object keyed by slot key`);
      }
    }

    if (slide.illustration !== undefined) {
      const ill = slide.illustration;
      if (!isObject(ill)) {
        add('error', at, 'illustration-not-object', `slide ${at}: "illustration" must be an object`);
      } else {
        const id = str(ill.id);
        if (!id) add('error', at, 'illustration-id', `slide ${at}: illustration.id is required`);
        else if (seenIds.has(id)) add('error', at, 'illustration-duplicate', `slide ${at}: illustration id "${id}" is used twice`);
        else seenIds.add(id);
        if (ill.role !== undefined && !ILLUSTRATION_ROLES.includes(ill.role)) {
          add('warning', at, 'illustration-role', `slide ${at}: illustration role "${ill.role}" is not ${ILLUSTRATION_ROLES.join('|')}`);
        }
        if (!str(ill.subject)) add('warning', at, 'illustration-subject', `slide ${at}: illustration "${id}" has no subject; the prompt will be generic`);
      }
    }
  });
  return issues;
}

/* ---------------------------------------------------------------- */
/* Backgrounds                                                       */
/* ---------------------------------------------------------------- */

function slideBackgroundSpec(slide, meta) {
  const own = slide.background;
  const ownIsObject = isObject(own);
  const image = str(ownIsObject ? own.image : '') || str(slide.backgroundImage) || str(meta.backgroundImage) || '';
  const preset = str(ownIsObject ? own.preset || own.background : own) || str(meta.background) || 'balanced';
  const motifs = Array.isArray(ownIsObject && own.motifs) ? own.motifs : Array.isArray(slide.motifs) ? slide.motifs : Array.isArray(meta.motifs) ? meta.motifs : [];
  const ribbonSide = str(ownIsObject && own.ribbonSide) || str(slide.ribbonSide) || str(meta.ribbonSide) || 'right';
  // A plain motif id becomes a background whisper; explicit objects keep their own opacity.
  const softened = motifs.map((m) => (typeof m === 'string' ? { id: m, opacity: 0.06 } : m));
  return { preset, motifs: softened, ribbonSide, image };
}

function backgroundKey(spec) {
  const norm = spec.image
    ? { image: spec.image }
    : {
        preset: spec.preset,
        ribbonSide: spec.ribbonSide,
        motifs: spec.motifs.map((m) => (typeof m === 'string' ? { id: m } : m)),
      };
  return crypto.createHash('sha1').update(JSON.stringify(norm)).digest('hex').slice(0, 12);
}

/** A plate supplied by the author (already framed, e.g. a fixed house style). */
async function prepareSuppliedPlate(file, dir) {
  const abs = path.isAbsolute(file) ? file : path.resolve(dir, file);
  if (!fs.existsSync(abs)) return null;
  const meta = await sharp(abs).metadata();
  const bytes = await sharp(abs)
    .resize({ width: CANVAS.w, height: CANVAS.h, fit: 'cover', withoutEnlargement: false })
    .toColourspace('srgb')
    .jpeg({ quality: 94, mozjpeg: true })
    .toBuffer();
  return { buffer: bytes, width: meta.width, height: meta.height };
}

async function prepareBackgrounds(specs, dir, contentDir) {
  const plates = new Map();
  for (const spec of specs.values()) {
    const key = backgroundKey(spec);
    if (plates.has(key)) continue;
    if (spec.image) {
      const supplied = await prepareSuppliedPlate(spec.image, contentDir);
      if (!supplied) {
        throw new BuildError(`backgroundImage not found: ${spec.image}`);
      }
      const file = path.join(dir, `bg-${key}.jpg`);
      await fsp.mkdir(dir, { recursive: true });
      await fsp.writeFile(file, supplied.buffer);
      plates.set(key, { key, file, bytes: await fsp.readFile(file), supplied: true });
      continue;
    }
    const file = path.join(dir, `bg-${key}.png`);
    if (!fs.existsSync(file)) {
      const tmp = `${file}.tmp.png`;
      await renderBackground(
        {
          preset: spec.preset,
          ribbon: spec.ribbonSide !== 'none' && spec.preset !== 'minimal',
          ribbonSide: spec.ribbonSide === 'left' ? 'left' : 'right',
          motifs: spec.motifs,
        },
        tmp,
        { width: CANVAS.w },
      );
      const packed = await sharp(tmp).png({ compressionLevel: 9 }).toBuffer();
      await fsp.writeFile(file, packed);
      await fsp.rm(tmp, { force: true });
    }
    plates.set(key, { key, file, bytes: await fsp.readFile(file) });
  }
  return plates;
}

/* ---------------------------------------------------------------- */
/* Images                                                            */
/* ---------------------------------------------------------------- */

async function findImage(dir, id) {
  if (!dir) return null;
  for (const ext of IMAGE_EXT) {
    const file = path.join(dir, `${id}${ext}`);
    if (fs.existsSync(file)) return file;
  }
  return null;
}

/**
 * Process the images a human dropped in `imagesDir` so they can be placed on the
 * paper plate. Returns `Map<id, {buffer,width,height,treatment}>`.
 */
async function prepareIllustrations(entries, imagesDir, { report }) {
  const prepared = new Map();
  if (!imagesDir) return prepared;
  const processedDir = path.join(imagesDir, 'processed');
  for (const entry of entries) {
    const file = await findImage(imagesDir, entry.id);
    if (!file) continue;
    const treatment = entry.treatment;
    const output = path.join(processedDir, `${entry.id}.png`);
    await fsp.mkdir(processedDir, { recursive: true });
    const result = await processIllustration({
      input: file,
      output,
      mode: treatment,
      tint: ROLE_TINT[entry.role] || undefined,
      fade: entry.role === 'cover' ? 0.1 : 0.14,
      maxSize: Math.max(1200, Math.round(Math.max(entry.size.width, entry.size.height) * 2)),
    });
    const buffer = await fsp.readFile(result.output);
    prepared.set(entry.id, { buffer, width: result.width, height: result.height, treatment, file });
    report.images.inserted.push({ id: entry.id, slide: entry.slide, file, output: result.output });
  }
  return prepared;
}

function placeholderLabel(role) {
  return `配图占位 · ${role}`;
}

/* ---------------------------------------------------------------- */
/* Supplied media (real photographs, diagrams, clips)                */
/* ---------------------------------------------------------------- */

/** Every file path the content document points at through photo/gallery/evidence/logo/video. */
function collectMediaRefs(slides, meta) {
  const photos = new Map(); // path -> { kind: 'photo' }
  const videos = new Map();
  const addPhoto = (file) => {
    if (typeof file === 'string' && file.trim()) photos.set(file.trim(), {});
  };
  const addVideo = (file) => {
    if (typeof file === 'string' && file.trim()) videos.set(file.trim(), {});
  };
  if (meta && typeof meta.logo === 'string') addPhoto(meta.logo);
  for (const slide of slides) {
    if (!slide || typeof slide !== 'object') continue;
    if (slide.photo && typeof slide.photo === 'object') addPhoto(slide.photo.file);
    if (slide.video && typeof slide.video === 'object') addVideo(slide.video.file);
    if (Array.isArray(slide.items)) {
      for (const item of slide.items) {
        if (item && typeof item === 'object' && item.image) addPhoto(item.image);
      }
    }
  }
  return { photos, videos };
}

/**
 * Load the supplied graphics once per file: capped in size, kept in colour,
 * never keyed or tinted. Returns `Map<absPath, {buffer,width,height}>`.
 */
async function preparePhotos(refs, contentDir, outDir, { report }) {
  const prepared = new Map();
  const cacheDir = path.join(outDir, '_media');
  for (const file of refs.keys()) {
    const abs = path.isAbsolute(file) ? file : path.resolve(contentDir, file);
    if (!fs.existsSync(abs)) {
      report.missingMedia.push({ file, kind: 'photo' });
      continue;
    }
    const meta = await sharp(abs).metadata();
    const maxW = 1800;
    const scale = Math.min(1, maxW / (meta.width || maxW));
    const pipeline = sharp(abs)
      .rotate()
      .resize({ width: Math.round((meta.width || maxW) * scale), withoutEnlargement: true })
      .toColourspace('srgb');
    // photographs stay JPEG (a 1800 px PNG would bloat the deck); artwork with
    // transparency keeps its alpha as PNG
    const keepAlpha = Boolean(meta.hasAlpha);
    const buffer = keepAlpha
      ? await pipeline.png({ compressionLevel: 9 }).toBuffer()
      : await pipeline.jpeg({ quality: 90, mozjpeg: true }).toBuffer();
    const out = await sharp(buffer).metadata();
    await fsp.mkdir(cacheDir, { recursive: true });
    prepared.set(abs, { buffer, width: out.width, height: out.height, format: keepAlpha ? 'png' : 'jpeg' });
    report.media.photos.push({ file, width: out.width, height: out.height, format: keepAlpha ? 'png' : 'jpeg' });
  }
  return prepared;
}

/** Extract a poster frame from a clip with ffmpeg; falls back to the first decodable frame. */
function videoPoster(file, atSeconds, outFile) {
  const run = spawnSync('ffmpeg', ['-y', '-loglevel', 'error', '-ss', String(atSeconds), '-i', file,
    '-frames:v', '1', '-q:v', '3', outFile], { encoding: 'utf8' });
  if (run.status === 0 && fs.existsSync(outFile) && fs.statSync(outFile).size > 0) return outFile;
  const retry = spawnSync('ffmpeg', ['-y', '-loglevel', 'error', '-i', file,
    '-frames:v', '1', '-q:v', '3', outFile], { encoding: 'utf8' });
  if (retry.status === 0 && fs.existsSync(outFile)) return outFile;
  return null;
}

async function prepareVideos(refs, contentDir, outDir, { report }) {
  const prepared = new Map();
  const cacheDir = path.join(outDir, '_media');
  for (const file of refs.keys()) {
    const abs = path.isAbsolute(file) ? file : path.resolve(contentDir, file);
    if (!fs.existsSync(abs)) {
      report.missingMedia.push({ file, kind: 'video' });
      continue;
    }
    const data = new Uint8Array(await fsp.readFile(abs));
    await fsp.mkdir(cacheDir, { recursive: true });
    const posterFile = path.join(cacheDir, `${crypto.createHash('sha1').update(abs).digest('hex').slice(0, 10)}.jpg`);
    const posterPath = videoPoster(abs, 1, posterFile);
    const poster = posterPath ? new Uint8Array(await fsp.readFile(posterFile)) : null;
    const posterMeta = poster ? await sharp(Buffer.from(poster)).metadata() : null;
    prepared.set(abs, {
      data,
      poster,
      width: posterMeta?.width || 16,
      height: posterMeta?.height || 9,
    });
    report.media.videos.push({ file, bytes: data.byteLength, poster: Boolean(poster), width: posterMeta?.width, height: posterMeta?.height });
  }
  return prepared;
}

/** Contain-fit `src` inside `box`, centred. */
function containBox(src, box) {
  const scale = Math.min(box.w / src.width, box.h / src.height);
  const w = Math.round(src.width * scale);
  const h = Math.round(src.height * scale);
  return { x: box.x + (box.w - w) / 2, y: box.y + (box.h - h) / 2, w, h };
}

/** Dashed frame used when a supplied file is missing, so the gap is visible. */
function missingFrame(slide, box, label, name) {
  const frame = K.addSlideShape(slide, {
    preset: 'roundRect', x: px(box.x), y: px(box.y), w: px(box.w), h: px(box.h), name,
  });
  K.clearShapeFill(frame);
  K.setShapeStroke(frame, { color: PALETTE.red500, widthEmu: Math.round(1.6 * 6350), opacity: 0.45 });
  K.setShapeStrokeDash(frame, 'dash');
  K.setShapeAdjustValues(frame, { adj: 26000 });
  addText(slide, { x: box.x, y: box.y + box.h / 2 - 22, w: box.w, h: 44 }, [
    para(label, { size: 15, color: DIM }),
  ], { name: `${name}-label`, align: 'center', anchor: 'center' });
  return frame;
}

/** Place a supplied photograph or graphic, contained inside `box`. */
function placePhoto(slide, box, spec, kind, env) {
  const file = str(spec && spec.file);
  if (!file) return null;
  const img = env.photos.get(env.resolve(file));
  if (!img) return missingFrame(slide, box, `素材缺失 · ${path.basename(file)}`, `photo:${path.basename(file)}`);
  const pad = spec.card ? 14 : 0;
  // the card keeps the picture inset by its own padding, so the card never
  // leaves the layout's box (and never crosses the safe area)
  const fitted = containBox(img, pad ? { x: box.x + pad, y: box.y + pad, w: box.w - pad * 2, h: box.h - pad * 2 } : box);
  // A supplied diagram usually comes on a white plate; a paper-white card with a
  // hairline edge makes it read as a figure instead of a pasted screenshot.
  if (spec.card) {
    const card = K.addSlideShape(slide, {
      preset: 'roundRect',
      x: px(fitted.x - pad),
      y: px(fitted.y - pad),
      w: px(fitted.w + pad * 2),
      h: px(fitted.h + pad * 2),
      name: `card:${path.basename(file)}`,
    });
    K.setShapeFill(card, '#FFFFFF');
    K.setShapeStroke(card, { color: '#E2D8C3', widthEmu: Math.round(1 * 6350) });
    K.setShapeAdjustValues(card, { adj: 12000 });
  }
  const picture = K.addSlideImage(slide, img.buffer, {
    x: px(fitted.x),
    y: px(fitted.y),
    w: px(fitted.w),
    h: px(fitted.h),
    format: img.format || 'png',
    name: `photo:${path.basename(file)}`,
  });
  if (kind !== 'logo') {
    // a hairline edge keeps a dark photograph from bleeding into the paper
    K.setShapeStroke(picture, { color: '#E2D8C3', widthEmu: 6350 });
  }
  const alt = str(spec.alt) || str(spec.caption) || path.basename(file);
  K.setShapeDescription(picture, alt);
  K.setShapeAltTitle(picture, alt);
  return picture;
}

/** Embed a clip with its poster frame; click to play, source audio kept. */
function placeVideo(slide, box, spec, env) {
  const file = str(spec && spec.file);
  if (!file) return null;
  const clip = env.videos.get(env.resolve(file));
  if (!clip) return missingFrame(slide, box, `视频缺失 · ${path.basename(file)}`, `video:${path.basename(file)}`);
  const fitted = containBox({ width: clip.width, height: clip.height }, box);
  const shape = K.addSlideMedia(slide, {
    kind: 'video',
    data: clip.data,
    x: px(fitted.x),
    y: px(fitted.y),
    w: px(fitted.w),
    h: px(fitted.h),
    poster: clip.poster || undefined,
    name: `video:${path.basename(file)}`,
  });
  K.setShapeMediaPlayback(shape, { autoplay: false, loop: false, muted: false, fullScreen: false, hideWhenStopped: false, rewindAfterPlaying: true });
  const alt = str(spec.alt) || str(spec.caption) || path.basename(file);
  K.setShapeDescription(shape, alt);
  K.setShapeAltTitle(shape, alt);
  return shape;
}

/** Draw the deck mark (meta.logo) contained in `box`. */
function placeLogo(slide, box, env) {
  if (!env.logoFile) return null;
  return placePhoto(slide, box, { file: env.logoFile, alt: str(env.meta && env.meta.title) || 'logo' }, 'logo', env);
}

/**
 * Place an illustration: a dashed placeholder in pass 1, the processed picture
 * in pass 2, always inside the layout's box.
 */
function placeIllustration(slide, box, ill, role, env) {
  const prepared = env.images.get(ill.id);
  if (prepared) {
    const fitted = containBox(prepared, box);
    const picture = K.addSlideImage(slide, prepared.buffer, {
      x: px(fitted.x),
      y: px(fitted.y),
      w: px(fitted.w),
      h: px(fitted.h),
      format: 'png',
      name: `img:${ill.id}`,
    });
    K.setShapeDescription(picture, str(ill.subject) || str(ill.id));
    K.setShapeAltTitle(picture, str(ill.alt) || str(ill.id));
    return picture;
  }

  // Preview the role's aspect so pass 1 already shows the silhouette pass 2 fills.
  const [aw, ah] = role === 'cover' ? [3, 2] : [1, 1];
  const frameBox = containBox({ width: aw * 1000, height: ah * 1000 }, box);
  const frame = K.addSlideShape(slide, {
    preset: 'roundRect',
    x: px(frameBox.x),
    y: px(frameBox.y),
    w: px(frameBox.w),
    h: px(frameBox.h),
    name: `img:${ill.id}`,
  });
  K.clearShapeFill(frame);
  K.setShapeStroke(frame, { color: PALETTE.red500, widthEmu: Math.round(1.6 * 6350), opacity: 0.45 });
  K.setShapeStrokeDash(frame, 'dash');
  K.setShapeAdjustValues(frame, { adj: 26000 });
  K.setShapeDescription(frame, str(ill.subject) || str(ill.id));
  K.setShapeAltTitle(frame, `illustration: ${ill.id}`);
  addText(slide, { x: frameBox.x, y: frameBox.y + frameBox.h / 2 - 22, w: frameBox.w, h: 44 }, [
    para(placeholderLabel(role), { size: 16, color: DIM }),
  ], { name: `img-label:${ill.id}`, align: 'center', anchor: 'center' });
  return frame;
}

function illustrationEntry(slide, index, layout, contentMeta) {
  const ill = slide.illustration;
  if (!ill) return null;
  const box = illustrationBox(layout, slide);
  const role = ILLUSTRATION_ROLES.includes(ill.role) ? ill.role : (box && box.role) || 'highlight';
  const prompt = buildPrompt({ role, subject: str(ill.subject) || 'a quiet emblem for this slide' });
  const treatment = ill.treatment && ROLE_TREATMENT[role] ? ill.treatment : ROLE_TREATMENT[role];
  return {
    id: str(ill.id),
    slide: index + 1,
    layout,
    role,
    aspect: prompt.aspect_ratio,
    size: { width: box ? box.w : 0, height: box ? box.h : 0 },
    subject: str(ill.subject),
    prompt,
    file: `${str(ill.id)}.png`,
    treatment,
    mood: ill.mood || null,
  };
}

/* ---------------------------------------------------------------- */
/* Component slots                                                   */
/* ---------------------------------------------------------------- */

function walkShapes(slide) {
  const out = [];
  const visit = (shape) => {
    out.push(shape);
    if (K.getShapeKind(shape) === 'group') {
      for (const child of K.getGroupChildren(shape)) visit(child);
    }
  };
  for (const shape of K.getSlideShapes(slide)) visit(shape);
  return out;
}

const PALETTE_SERIES = [PALETTE.red500, PALETTE.navy, PALETTE.gold, PALETTE.red700, PALETTE.red800, PALETTE.gold2];

/**
 * Fill one component slide.
 * @returns {Array<{level:string, code:string, message:string}>}
 */
function fillComponent(slide, record, data, { strict, fit, report, slideNo }) {
  const issues = [];
  const note = (level, code, message) => issues.push({ level, slide: slideNo, code, message });
  const shapes = walkShapes(slide);
  const byName = new Map();
  for (const shape of shapes) byName.set(K.getShapeName(shape), shape);
  const charts = K.getSlideCharts(slide);
  const chartSlots = record.slots.filter((s) => s.type === 'chart');
  const slots = data.slots && typeof data.slots === 'object' ? data.slots : {};

  const known = new Set(record.slots.map((s) => s.key));
  for (const key of Object.keys(slots)) {
    if (!known.has(key)) {
      note('warning', 'slot-unknown', `component ${record.id}: slot "${key}" is not in the manifest; ignored`);
    }
  }

  for (const slot of record.slots) {
    const value = slots[slot.key];
    const empty = value === undefined || value === null || (typeof value === 'string' && value.trim() === '');

    if (slot.type === 'chart') {
      const chartIndex = chartSlots.indexOf(slot);
      const named = byName.get(`slot:${slot.key}`);
      const chart = named
        ? charts.find((c) => K.getShapeId(c.shape) === K.getShapeId(named))
        : charts[chartIndex];
      if (!chart) {
        note('warning', 'chart-missing', `component ${record.id}: no chart found for slot "${slot.key}"`);
        continue;
      }
      if (empty) {
        const categories = (slot.sample && slot.sample.categories) || [];
        const spec = neutralChartSpec(chart.spec, categories, slot.series || 1);
        if (spec) K.setChartSpec(chart, spec);
        note(strict ? 'error' : 'warning', 'slot-empty', `component ${record.id}: chart slot "${slot.key}" has no data${strict ? '' : ' (axis frame only)'}`);
        continue;
      }
      const spec = chartSpecFrom(chart.spec, value, slot, (msg) => note('warning', 'chart-data', msg));
      if (!spec) {
        note('warning', 'chart-unreadable', `component ${record.id}: chart slot "${slot.key}" uses a chart kind the library cannot rewrite`);
        continue;
      }
      K.setChartSpec(chart, spec);
      continue;
    }

    const shape = byName.get(`slot:${slot.key}`);
    if (!shape) {
      note('warning', 'slot-shape-missing', `component ${record.id}: no shape named slot:${slot.key}`);
      continue;
    }
    if (empty) {
      if ((record.optional || []).includes(slot.key)) {
        K.setShapeText(shape, '');
      } else {
        K.setShapeText(shape, '');
        note(strict ? 'error' : 'warning', 'slot-empty', `component ${record.id}: slot "${slot.key}" is empty${strict ? '' : ' (cleared)'}`);
      }
      continue;
    }

    const text = String(value).replace(/\r\n?/g, '\n');
    K.setShapeText(shape, text);
    const length = [...text].length;
    const limit = Number.isFinite(slot.maxChars) ? slot.maxChars : null;
    if (limit && length > limit) {
      const over = { slide: slideNo, component: record.id, key: slot.key, chars: length, maxChars: limit };
      report.overLength.push(over);
      let message = `component ${record.id}: slot "${slot.key}" has ${length} chars, capacity ${limit}`;
      if (fit) {
        const steps = length > limit * 1.25 ? 2 : 1;
        const base = Number.isFinite(slot.fontPt) && slot.fontPt > 0 ? slot.fontPt : null;
        if (base) {
          K.setShapeTextFormat(shape, { size: Math.max(11, Math.round((base * (steps === 2 ? 0.84 : 0.92)) * 10) / 10) });
          message += `; shrunk ${steps} step${steps > 1 ? 's' : ''}`;
        }
      }
      note('warning', 'slot-over-length', message);
    }
  }
  return issues;
}

function chartSpecFrom(base, value, slot, warn) {
  if (!base || !Array.isArray(base.series)) return null;
  const categories = Array.isArray(value.categories) ? value.categories.map(String) : [];
  const series = Array.isArray(value.series) ? value.series : [];
  if (!categories.length) {
    warn(`chart slot "${slot.key}": no categories given`);
    return null;
  }
  if (slot.categories && categories.length !== slot.categories) {
    warn(`chart slot "${slot.key}": ${categories.length} categories, component expects ${slot.categories}`);
  }
  if (!series.length) {
    warn(`chart slot "${slot.key}": no series given`);
    return null;
  }
  if (slot.series && series.length !== slot.series) {
    warn(`chart slot "${slot.key}": ${series.length} series, component expects ${slot.series}`);
  }
  const merged = series.map((s, i) => {
    const previous = base.series[i] || {};
    const values = (Array.isArray(s.values) ? s.values : []).map((v) => (Number.isFinite(Number(v)) ? Number(v) : null));
    return {
      ...previous,
      name: str(s.name) || previous.name || `Series ${i + 1}`,
      values,
      color: str(s.color) || previous.color || PALETTE_SERIES[i % PALETTE_SERIES.length],
    };
  });
  return { ...base, categories, series: merged };
}

function neutralChartSpec(base, categories, seriesCount) {
  if (!base || !Array.isArray(base.series)) return null;
  const cats = categories.length ? categories.map(() => '') : ['', '', ''];
  const series = base.series.slice(0, Math.max(1, seriesCount)).map((s, i) => ({
    ...s,
    name: '',
    values: cats.map(() => 0),
    color: PALETTE_SERIES[i % PALETTE_SERIES.length],
  }));
  return { ...base, categories: cats, series };
}

/* ---------------------------------------------------------------- */
/* Media sharing                                                     */
/* ---------------------------------------------------------------- */

const sha1 = (bytes) => crypto.createHash('sha1').update(bytes).digest('hex');

/**
 * Collapse byte-identical `/ppt/media` parts and repoint their relationships.
 * office-kit embeds a fresh media part per `setSlideBackgroundImage` call, so
 * N slides sharing one plate would otherwise carry N copies.
 * @returns {Buffer} the rewritten package (unchanged when nothing was shared)
 */
export function shareIdenticalMedia(buffer) {
  const files = unzipSync(new Uint8Array(buffer));
  const groups = new Map();
  for (const key of Object.keys(files)) {
    if (!/^\/?ppt\/media\//.test(key)) continue;
    const hash = sha1(files[key]);
    if (!groups.has(hash)) groups.set(hash, []);
    groups.get(hash).push(key);
  }
  const repoint = new Map();
  for (const keys of groups.values()) {
    if (keys.length < 2) continue;
    keys.sort();
    const [keep, ...dups] = keys;
    for (const dup of dups) repoint.set(path.posix.basename(dup), path.posix.basename(keep));
  }
  if (!repoint.size) return buffer;

  for (const key of Object.keys(files)) {
    if (!key.endsWith('.rels')) continue;
    let text = strFromU8(files[key]);
    let changed = false;
    for (const [dup, keep] of repoint) {
      const needle = `media/${dup}`;
      if (text.includes(needle)) {
        text = text.split(needle).join(`media/${keep}`);
        changed = true;
      }
    }
    if (changed) files[key] = strToU8(text);
  }
  for (const dup of repoint.keys()) {
    for (const key of Object.keys(files)) {
      if (path.posix.basename(key) === dup && /^\/?ppt\/media\//.test(key)) delete files[key];
    }
  }
  return Buffer.from(zipSync(files, { level: 6, mtime: new Date('2000-01-01T00:00:00Z') }));
}

/* ---------------------------------------------------------------- */
/* Build                                                             */
/* ---------------------------------------------------------------- */

/**
 * Build a deck from content.json.
 * @param {object} content parsed content document
 * @param {object} opts
 * @param {string} opts.out destination pptx
 * @param {string} [opts.contentDir] where content.json lives (meta.images is relative to it)
 * @param {string} [opts.images] image directory to read from
 * @param {boolean} [opts.strict] treat unfilled non-optional slots as errors
 * @param {boolean} [opts.fit] shrink over-long slot text
 * @param {(msg:string)=>void} [opts.log]
 * @returns {Promise<object>} the build report
 */
export async function buildDeck(content, opts = {}) {
  const out = path.resolve(opts.out || 'out/deck.pptx');
  const outDir = path.dirname(out);
  const contentDir = path.resolve(opts.contentDir || process.cwd());
  const log = opts.log || (() => {});
  const meta = isObject(content.meta) ? content.meta : {};
  const slides = Array.isArray(content.slides) ? content.slides : [];

  const report = {
    out,
    slides: slides.length,
    warnings: [],
    errors: [],
    missingImages: [],
    overLength: [],
    components: [],
    images: { dir: null, manifest: null, prompts: null, inserted: [] },
    media: { photos: [], videos: [] },
    missingMedia: [],
    backgrounds: [],
    mediaParts: 0,
  };

  // --- component library is required only when the content uses it ----------
  let manifest = null;
  try {
    manifest = loadManifest();
  } catch (err) {
    manifest = null;
  }

  const issues = validateContent(content, { manifest: manifest || undefined });
  report.errors.push(...issues.filter((i) => i.level === 'error'));
  report.warnings.push(...issues.filter((i) => i.level === 'warning'));
  const usesComponents = slides.some((s) => isObject(s) && (s.layout === 'component' || s.layout === 'component-title-zone'));
  if (usesComponents && !manifest) {
    report.errors.push({
      level: 'error', slide: null, code: 'component-library-missing',
      message: 'component slides need assets/components/manifest.json; run `node scripts/prepare-components.mjs` first',
    });
  }
  if (report.errors.length) throw new BuildError('content.json is not buildable', report.errors);

  // --- prepared async work ------------------------------------------------
  const basePath = await ensureBaseTemplate();
  const pres = await loadPresentationFile(basePath);
  const layout = blankLayout(pres);

  const bgSpecs = new Map();
  slides.forEach((slide, i) => bgSpecs.set(i, slideBackgroundSpec(slide, meta)));
  const plates = await prepareBackgrounds(bgSpecs, path.join(outDir, '_backgrounds'), contentDir);

  const artStyle = ART_STYLES[meta.artTextStyle] ? meta.artTextStyle : 'brush-red';
  const artTitles = new Map();
  await Promise.all(
    slides.map(async (slide, i) => {
      if (!slide.artTitle || !['cover', 'section', 'closing'].includes(slide.layout) || !str(slide.title)) return;
      const height = slide.layout === 'cover' ? 148 : slide.layout === 'section' ? 132 : 152;
      const art = await renderArtText({
        text: str(slide.title),
        style: artStyle,
        height,
        maxWidth: slide.layout === 'cover' ? 820 : slide.layout === 'section' ? 780 : 1300,
        align: slide.layout === 'closing' ? 'center' : 'left',
      });
      artTitles.set(i, { ...art, text: str(slide.title) });
    }),
  );

  // illustrations: entries first (they define the prompt/pass-1 manifest), then files
  const illEntries = [];
  slides.forEach((slide, i) => {
    const entry = illustrationEntry(slide, i, slide.layout, meta);
    if (entry) illEntries.push(entry);
  });
  const imagesDir = opts.images
    ? path.resolve(opts.images)
    : str(meta.images)
      ? path.resolve(contentDir, meta.images)
      : path.join(outDir, 'images');
  report.images.dir = imagesDir;
  const preparedImages = await prepareIllustrations(illEntries, imagesDir, { report });
  for (const entry of illEntries) {
    if (!preparedImages.has(entry.id)) report.missingImages.push({ id: entry.id, slide: entry.slide, file: path.join(imagesDir, entry.file) });
  }

  const mediaRefs = collectMediaRefs(slides, meta);
  const photos = await preparePhotos(mediaRefs.photos, contentDir, outDir, { report });
  const videos = await prepareVideos(mediaRefs.videos, contentDir, outDir, { report });
  const mediaEnv = {
    photos,
    videos,
    meta,
    logoFile: str(meta.logo),
    resolve: (file) => (path.isAbsolute(file) ? file : path.resolve(contentDir, file)),
  };

  const componentDeck = usesComponents ? await loadPresentationFile(COMPONENTS_PPTX) : null;
  const componentSlides = componentDeck ? K.getSlides(componentDeck) : [];

  // --- draw ---------------------------------------------------------------
  const slideIssues = [];
  for (let i = 0; i < slides.length; i += 1) {
    const data = slides[i];
    const kind = data.layout === 'component-title-zone' ? 'component' : data.layout;
    let slide;
    if (kind === 'component') {
      const record = getComponent(data.component);
      const source = componentSlides[(record.sourceIndex || 1) - 1];
      if (!source) throw new BuildError(`component ${record.id}: source slide ${record.sourceIndex} is missing from components.pptx`);
      slide = K.importSlide(pres, source, layout);
      K.clearSlideBackground(slide);
      report.components.push({ slide: i + 1, id: record.id });
      slideIssues.push(...fillComponent(slide, record, data, { strict: opts.strict, fit: opts.fit, report, slideNo: i + 1 }));
    } else {
      slide = K.addSlide(pres, { layout });
    }

    const bg = bgSpecs.get(i);
    const plate = plates.get(backgroundKey(bg));
    K.setSlideBackgroundImage(slide, new Uint8Array(plate.bytes));
    report.backgrounds.push({ slide: i + 1, key: plate.key, supplied: Boolean(plate.supplied) });

    const sheet = new Sheet(slide, {
      pageNo: i + 1,
      total: slides.length,
      meta,
      artStyle,
      artTitle: (text, box, o) => {
        const art = artTitles.get(i);
        if (!art) return null;
        const maxH = o.maxHeight || box.h;
        const scale = Math.min(box.w / art.width, maxH / art.height, 1);
        const w = Math.round(art.width * scale);
        const h = Math.round(art.height * scale);
        const align = o.align || 'left';
        const x = align === 'center' ? box.x + (box.w - w) / 2 : align === 'right' ? box.x + box.w - w : box.x;
        const y = o.anchor === 'top' ? box.y : box.y + box.h - h;
        const picture = K.addSlideImage(slide, art.png, {
          x: px(x), y: px(y), w: px(w), h: px(h), format: 'png', name: 'title-art',
        });
        K.setShapeDescription(picture, art.text);
        K.setShapeAltTitle(picture, art.text);
        return picture;
      },
      placeIllustration: (s, box, ill, role) => placeIllustration(s, box, ill, role, { images: preparedImages }),
      placePhoto: (s, box, spec, kind) => placePhoto(s, box, spec, kind, mediaEnv),
      placeVideo: (s, box, spec) => placeVideo(s, box, spec, mediaEnv),
      placeLogo: (s, box) => placeLogo(s, box, mediaEnv),
      mediaSize: (spec) => {
        const file = str(spec && spec.file);
        if (!file) return null;
        const abs = mediaEnv.resolve(file);
        const img = photos.get(abs);
        if (img) return { width: img.width, height: img.height };
        const clip = videos.get(abs);
        return clip ? { width: clip.width, height: clip.height } : null;
      },
    });

    drawLayout(kind, sheet, data);
    if (kind !== 'cover' && kind !== 'closing') sheet.footer();

    const notes = [data.artTitle && ['cover', 'section', 'closing'].includes(kind) ? str(data.title) : '', str(data.notes)]
      .filter(Boolean)
      .join('\n\n');
    if (notes) K.setSlideNotes(slide, notes);
  }

  report.warnings.push(...slideIssues.filter((i) => i.level === 'warning'));
  report.errors.push(...slideIssues.filter((i) => i.level === 'error'));
  if (report.errors.length) throw new BuildError('build stopped on slot errors (--strict)', report.errors);

  // --- document properties, package, validation ---------------------------
  const stamp = str(meta.created) || '2000-01-01T00:00:00Z';
  K.setCoreProperties(pres, {
    title: str(meta.title) || 'Presentation',
    author: str(meta.author) || '',
    subject: str(meta.subject) || '',
    keywords: str(meta.keywords) || '',
    created: stamp,
    modified: str(meta.modified) || stamp,
  });

  const validation = K.validatePresentation(pres);
  if (validation.length) throw new BuildError('presentation failed validation', validation);

  await fsp.mkdir(outDir, { recursive: true });
  const rawTmp = path.join(outDir, `.${path.basename(out, '.pptx')}.raw.pptx`);
  await savePresentationToFile(pres, rawTmp);
  const shared = shareIdenticalMedia(await fsp.readFile(rawTmp));
  await fsp.writeFile(out, shared);
  await fsp.rm(rawTmp, { force: true });
  report.mediaParts = Object.keys(unzipSync(new Uint8Array(shared))).filter((k) => /^\/?ppt\/media\//.test(k)).length;

  // --- two-pass handoff ----------------------------------------------------
  await writeImageHandoff(illEntries, imagesDir, report);

  return report;
}

/**
 * Write `manifest.json` + `PROMPTS.md` for the illustration pass.
 */
async function writeImageHandoff(entries, imagesDir, report) {
  await fsp.mkdir(imagesDir, { recursive: true });
  const manifestPath = path.join(imagesDir, 'manifest.json');
  const promptsPath = path.join(imagesDir, 'PROMPTS.md');
  const images = entries.map((e) => ({
    id: e.id,
    slide: e.slide,
    layout: e.layout,
    role: e.role,
    aspect: e.aspect,
    size: e.size,
    subject: e.subject,
    prompt: e.prompt,
    file: e.file,
    treatment: e.treatment,
  }));
  const manifest = { version: 1, dir: imagesDir, images };
  await fsp.writeFile(manifestPath, `${JSON.stringify(manifest, null, 2)}\n`);

  const lines = [
    '# Illustration prompts',
    '',
    'Generate each image, then save it in this folder under the file name given',
    '(`<id>.png`, or .jpg/.webp). White or transparent background is fine; the',
    'build keys it out, tints it per role and fits it into its slot.',
    '',
  ];
  if (!images.length) lines.push('_No illustration slots in this deck._', '');
  for (const img of images) {
    const p = img.prompt;
    lines.push(
      `## ${img.id} — slide ${img.slide} (${img.layout})`,
      '',
      `- file: \`${img.file}\``,
      `- aspect: ${img.aspect} (generate ${p.image_size})`,
      `- treatment: ${img.treatment}`,
      `- subject: ${p.subject}`,
      '',
      '```text',
      `subject: ${p.subject}`,
      `style: ${p.style}`,
      `composition: ${p.composition}`,
      `lighting: ${p.lighting}`,
      '```',
      '',
    );
  }
  await fsp.writeFile(promptsPath, lines.join('\n'));
  report.images.manifest = manifestPath;
  report.images.prompts = promptsPath;
}
