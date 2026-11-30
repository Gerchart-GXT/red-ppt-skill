/**
 * Prompt construction for the text-to-image tool and post-processing of the
 * generated artwork so it can be dropped onto the paper plate.
 *
 * The scripts never call an image model; they only build the args for the
 * `generate_image` tool and then key / tint / feather the returned raster.
 */
import fsp from 'node:fs/promises';
import path from 'node:path';
import sharp from 'sharp';
import { PALETTE } from './palette.mjs';

const ROLE_DEFAULTS = {
  cover: {
    aspect_ratio: '3:2',
    image_size: '1536x1024',
    mood: 'calm, confident, editorial',
    composition: 'wide horizontal composition, subject placed slightly off-centre on the right third, generous empty margins on the left for a headline, nothing touching the edges, no frame, no border, no ground plane',
    framing: 'an emblematic wide scene',
  },
  section: {
    aspect_ratio: '1:1',
    image_size: '1024x1024',
    mood: 'quiet, ceremonial, composed',
    composition: 'single centred emblem in a square frame, generous empty margin on all sides, isolated object, no frame, no border, no ground plane',
    framing: 'a compact emblem',
  },
  highlight: {
    aspect_ratio: '1:1',
    image_size: '1024x1024',
    mood: 'crisp, light, confident',
    composition: 'single small spot illustration, centred with wide empty margins, minimal detail, readable at thumbnail size, no frame, no border',
    framing: 'a small spot illustration',
  },
  calligraphy: {
    aspect_ratio: '1:1',
    image_size: '1024x1024',
    mood: 'vigorous, gestural, hand-brushed',
    composition: 'characters centred, filling about two thirds of the canvas, generous white space around them, no frame, no border, no seal, no decoration',
    framing: 'brush calligraphy',
  },
};

const NEGATIVE =
  'No text, letters, numbers, logos, watermarks, signatures, brand marks or UI elements. No drop shadow, no vignette, no photorealism, no 3D render, no glow, no lens flare.';

const COLOUR_NAMES = {
  red500: 'vermilion red',
  red600: 'deep vermilion',
  red700: 'oxblood red',
  red800: 'dark oxblood',
  red900: 'near-black red',
  red950: 'black red',
  gold: 'antique gold',
  gold2: 'pale gold',
  ivory: 'warm paper white',
  paper: 'warm paper white',
  navy: 'deep navy',
};

const CORE_KEYS = ['red500', 'navy', 'gold', 'ivory'];

function palettePhrase(palette) {
  if (typeof palette === 'string' && palette.trim()) return palette.trim();
  const pal = palette && typeof palette === 'object' ? palette : PALETTE;
  const keys = pal === PALETTE || !palette ? CORE_KEYS : Object.keys(pal);
  const seen = new Set();
  const parts = [];
  for (const key of keys) {
    const value = pal[key];
    if (typeof value !== 'string' || !/^#[0-9a-f]{6}$/i.test(value)) continue;
    const id = value.toLowerCase();
    if (seen.has(id)) continue;
    seen.add(id);
    parts.push(`${COLOUR_NAMES[key] || key} ${value.toUpperCase()}`);
  }
  return parts.length ? parts.join(', ') : `${PALETTE.red500}, ${PALETTE.navy}, ${PALETTE.gold}, ${PALETTE.ivory}`;
}

/**
 * Build arguments for the `generate_image` tool.
 * @param {object} args
 * @param {'cover'|'section'|'highlight'|'calligraphy'} args.role
 * @param {string} args.subject what to draw (for calligraphy: the characters)
 * @param {string} [args.mood]
 * @param {object|string} [args.palette]
 * @returns {{subject:string, style:string, composition:string, lighting:string, aspect_ratio:string, image_size:string, text?:string}}
 */
export function buildPrompt({ role = 'cover', subject, mood, palette } = {}) {
  const base = ROLE_DEFAULTS[role];
  if (!base) throw new Error(`buildPrompt: unknown role "${role}" (have ${Object.keys(ROLE_DEFAULTS).join(', ')})`);
  if (typeof subject !== 'string' || !subject.trim()) throw new Error('buildPrompt: subject is required');

  const clean = subject.trim().replace(/\s+/g, ' ');
  const paletteText = palettePhrase(palette);
  const moodText = (mood && String(mood).trim()) || base.mood;
  const isCalligraphy = role === 'calligraphy';

  const style =
    (isCalligraphy
      ? 'hand-brushed Chinese calligraphy in dense black ink on pure white paper, visible dry-brush texture and natural stroke taper, single line of characters, no colour, no decoration'
      : `elegant restrained Chinese ink-and-gouache illustration with a linocut / woodcut propaganda-poster feel: flat graphic shapes, dry-brush contour lines, subtle paper granulation, limited palette of ${paletteText}`) +
    `, mood: ${moodText}. No gradients, no glow, no 3D rendering, no photorealism.`;

  const composition =
    `${base.composition}, isolated on a PURE WHITE background (#FFFFFF) with a clean cut-out edge, subject fully inside the canvas.` +
    (isCalligraphy ? '' : ` ${NEGATIVE}`);

  const lighting = 'flat, even, diffuse shadowless light from the front, uniform illumination, no cast shadow, no rim light, no vignette';

  const out = {
    subject: `${base.framing} of ${clean}`,
    style,
    composition,
    lighting,
    aspect_ratio: base.aspect_ratio,
    image_size: base.image_size,
  };
  if (isCalligraphy) {
    out.subject = `single line of Chinese brush calligraphy reading "${clean}"`;
    out.text = clean;
    out.style = style;
  }
  return out;
}

/* ------------------------------------------------------------------ */
/* Raster post-processing                                             */
/* ------------------------------------------------------------------ */

function hexToRgb(hex) {
  const clean = String(hex || '').replace('#', '');
  if (!/^[0-9a-f]{6}$/i.test(clean)) throw new Error(`invalid colour: ${hex}`);
  return [parseInt(clean.slice(0, 2), 16), parseInt(clean.slice(2, 4), 16), parseInt(clean.slice(4, 6), 16)];
}

function clamp01(v) {
  return v < 0 ? 0 : v > 1 ? 1 : v;
}

/** 3x3 median on a byte plane: kills single-pixel speckle and scan stripes. */
function median3(src, w, h) {
  const out = new Uint8ClampedArray(src.length);
  const win = new Uint8Array(9);
  for (let y = 0; y < h; y += 1) {
    const y0 = y > 0 ? y - 1 : 0;
    const y1 = y < h - 1 ? y + 1 : h - 1;
    for (let x = 0; x < w; x += 1) {
      const x0 = x > 0 ? x - 1 : 0;
      const x1 = x < w - 1 ? x + 1 : w - 1;
      let k = 0;
      for (let yy = y0; yy <= y1; yy += 1) {
        for (let xx = x0; xx <= x1; xx += 1) win[k++] = src[yy * w + xx];
      }
      // insertion sort of at most nine values
      for (let i = 1; i < k; i += 1) {
        const v = win[i];
        let j = i - 1;
        while (j >= 0 && win[j] > v) {
          win[j + 1] = win[j];
          j -= 1;
        }
        win[j + 1] = v;
      }
      out[y * w + x] = win[(k - 1) >> 1];
    }
  }
  return out;
}

/** 3x3 erosion of a binary mask (0/255). */
function erode3(src, w, h) {
  const out = new Uint8ClampedArray(src.length);
  for (let y = 0; y < h; y += 1) {
    const y0 = y > 0 ? y - 1 : 0;
    const y1 = y < h - 1 ? y + 1 : h - 1;
    for (let x = 0; x < w; x += 1) {
      const x0 = x > 0 ? x - 1 : 0;
      const x1 = x < w - 1 ? x + 1 : w - 1;
      let min = 255;
      for (let yy = y0; yy <= y1 && min > 0; yy += 1) {
        for (let xx = x0; xx <= x1; xx += 1) {
          if (src[yy * w + xx] < min) {
            min = src[yy * w + xx];
            if (min === 0) break;
          }
        }
      }
      out[y * w + x] = min;
    }
  }
  return out;
}

/** Separable box blur (three passes ≈ gaussian) on a byte plane. */
function blurPlane(src, w, h, radius) {
  if (radius <= 0) return src;
  let a = Float32Array.from(src);
  let b = new Float32Array(src.length);
  const span = radius * 2 + 1;
  for (let pass = 0; pass < 3; pass += 1) {
    for (let y = 0; y < h; y += 1) {
      const row = y * w;
      let sum = 0;
      for (let x = -radius; x <= radius; x += 1) sum += a[row + Math.min(w - 1, Math.max(0, x))];
      for (let x = 0; x < w; x += 1) {
        b[row + x] = sum / span;
        sum += a[row + Math.min(w - 1, x + radius + 1)] - a[row + Math.max(0, x - radius)];
      }
    }
    [a, b] = [b, a];
    for (let x = 0; x < w; x += 1) {
      let sum = 0;
      for (let y = -radius; y <= radius; y += 1) sum += a[Math.min(h - 1, Math.max(0, y)) * w + x];
      for (let y = 0; y < h; y += 1) {
        b[y * w + x] = sum / span;
        sum += a[Math.min(h - 1, y + radius + 1) * w + x] - a[Math.max(0, y - radius) * w + x];
      }
    }
    [a, b] = [b, a];
  }
  return Uint8ClampedArray.from(a);
}

/** Flood fill background from the border over near-white pixels. */
function floodBackground(rgba, w, h, lum, whiteCut) {
  const n = w * h;
  const bg = new Uint8Array(n);
  const stack = new Int32Array(n);
  let sp = 0;
  const push = (idx) => {
    if (!bg[idx] && lum[idx] >= whiteCut) {
      bg[idx] = 1;
      stack[sp++] = idx;
    }
  };
  for (let x = 0; x < w; x += 1) {
    push(x);
    push((h - 1) * w + x);
  }
  for (let y = 0; y < h; y += 1) {
    push(y * w);
    push(y * w + w - 1);
  }
  while (sp > 0) {
    const idx = stack[--sp];
    const x = idx % w;
    const y = (idx / w) | 0;
    if (x > 0) push(idx - 1);
    if (x < w - 1) push(idx + 1);
    if (y > 0) push(idx - w);
    if (y < h - 1) push(idx + w);
  }
  const fg = new Uint8ClampedArray(n);
  for (let i = 0; i < n; i += 1) fg[i] = bg[i] ? 0 : 255;
  return fg;
}

function edgeMask(w, h, fade) {
  const mask = new Float32Array(w * h).fill(1);
  const f = clamp01(fade);
  if (f <= 0) return mask;
  const fx = Math.max(1, f * w);
  const fy = Math.max(1, f * h);
  for (let y = 0; y < h; y += 1) {
    const dy = Math.min(y, h - 1 - y) / fy;
    for (let x = 0; x < w; x += 1) {
      const dx = Math.min(x, w - 1 - x) / fx;
      const t = clamp01(Math.min(dx, dy));
      // ease-out: interior untouched, only the outermost band falls away
      mask[y * w + x] = 1 - Math.pow(1 - t, 3);
    }
  }
  return mask;
}

const MODES = ['ink', 'key-white', 'duotone', 'ghost'];

/**
 * Turn a generated illustration into a transparent, deck-ready PNG.
 * @param {object} args
 * @param {string|Buffer} args.input
 * @param {string} args.output
 * @param {'ink'|'key-white'|'duotone'|'ghost'} [args.mode]
 * @param {string} [args.tint]
 * @param {number} [args.fade]
 * @param {number} [args.maxSize]
 * @param {number} [args.threshold]
 * @returns {Promise<{output:string,width:number,height:number}>}
 */
export async function processIllustration({
  input,
  output,
  mode = 'ink',
  tint,
  fade = 0.12,
  maxSize = 1600,
  threshold,
} = {}) {
  if (!input) throw new Error('processIllustration: input is required');
  if (!output) throw new Error('processIllustration: output is required');
  if (!MODES.includes(mode)) throw new Error(`processIllustration: unknown mode "${mode}" (have ${MODES.join(', ')})`);

  const { data, info } = await sharp(input)
    .rotate()
    .resize({ width: maxSize, height: maxSize, fit: 'inside', withoutEnlargement: true })
    .toColourspace('srgb')
    .ensureAlpha()
    .raw()
    .toBuffer({ resolveWithObject: true });
  const w = info.width;
  const h = info.height;
  const n = w * h;
  const ch = info.channels;
  const src = new Uint8ClampedArray(data.buffer, data.byteOffset, data.length);

  const srcA = new Float32Array(n);
  const lum = new Float32Array(n);
  for (let i = 0; i < n; i += 1) {
    const o = i * ch;
    const a = ch === 4 ? src[o + 3] / 255 : 1;
    srcA[i] = a;
    // composite over white so transparent inputs behave like white-background art
    const r = src[o] * a + 255 * (1 - a);
    const g = src[o + 1] * a + 255 * (1 - a);
    const b = src[o + 2] * a + 255 * (1 - a);
    lum[i] = 0.2126 * r + 0.7152 * g + 0.0722 * b;
  }

  const cut = threshold === undefined ? null : Math.max(0, Math.min(1, Number(threshold))) * 255;
  const mask = edgeMask(w, h, fade);
  const out = new Uint8ClampedArray(n * 4);

  const tintHex = tint || (mode === 'ink' ? PALETTE.red600 : mode === 'ghost' ? PALETTE.navy : mode === 'duotone' ? PALETTE.red700 : null);
  const tintRgb = tintHex ? hexToRgb(tintHex) : null;
  const paper = hexToRgb(PALETTE.ivory);

  if (mode === 'ink') {
    const whiteCut = cut === null ? 0.9 * 255 : cut;
    const floor = Math.min(whiteCut - 6, whiteCut * 0.5);
    const alpha = new Uint8ClampedArray(n);
    for (let i = 0; i < n; i += 1) {
      const a = (whiteCut - lum[i]) / Math.max(18, whiteCut - floor);
      const v = clamp01(a);
      alpha[i] = v < 0.16 ? 0 : Math.round(Math.pow(v, 1.22) * 255);
    }
    const clean = median3(alpha, w, h);
    const [r, g, b] = tintRgb;
    for (let i = 0; i < n; i += 1) {
      const a = clean[i] * mask[i];
      const o = i * 4;
      out[o] = r;
      out[o + 1] = g;
      out[o + 2] = b;
      out[o + 3] = Math.round(a * srcA[i]);
    }
  } else {
    const whiteCut = cut === null ? 0.95 * 255 : cut;
    const fg = floodBackground(src, w, h, lum, whiteCut);
    const trimmed = erode3(fg, w, h);
    const soft = blurPlane(trimmed, w, h, 1);

    // Pixels within a couple of px of the cut edge are where the white matte
    // bleeds into the artwork. Track them so their alpha can follow darkness.
    const bgPlane = new Uint8ClampedArray(n);
    for (let i = 0; i < n; i += 1) bgPlane[i] = 255 - fg[i];
    const nearBg = blurPlane(bgPlane, w, h, 2);
    const haloRamp = Math.max(12, whiteCut * 0.35);

    if (mode === 'key-white') {
      for (let i = 0; i < n; i += 1) {
        const o = i * 4;
        let a = soft[i] / 255;
        if (nearBg[i] > 12) a *= clamp01((whiteCut - lum[i]) / haloRamp);
        out[o] = src[o];
        out[o + 1] = src[o + 1];
        out[o + 2] = src[o + 2];
        out[o + 3] = Math.round(a * 255 * mask[i] * srcA[i]);
      }
    } else if (mode === 'duotone') {
      const [r, g, b] = tintRgb;
      for (let i = 0; i < n; i += 1) {
        let a = soft[i] / 255;
        if (nearBg[i] > 12) a *= clamp01((whiteCut - lum[i]) / haloRamp);
        const dark = Math.pow(1 - lum[i] / 255, 0.9);
        const o = i * 4;
        out[o] = Math.round(paper[0] + (r - paper[0]) * dark);
        out[o + 1] = Math.round(paper[1] + (g - paper[1]) * dark);
        out[o + 2] = Math.round(paper[2] + (b - paper[2]) * dark);
        out[o + 3] = Math.round(a * 255 * mask[i] * srcA[i]);
      }
    } else {
      // ghost: flattened ink wash for use as a faint background overlay
      const [r, g, b] = tintRgb;
      for (let i = 0; i < n; i += 1) {
        const a = soft[i] / 255;
        const shade = lum[i] / 255;
        const o = i * 4;
        out[o] = Math.round(paper[0] + (r - paper[0]) * (1 - shade) * 0.75);
        out[o + 1] = Math.round(paper[1] + (g - paper[1]) * (1 - shade) * 0.75);
        out[o + 2] = Math.round(paper[2] + (b - paper[2]) * (1 - shade) * 0.75);
        out[o + 3] = Math.round(a * 0.4 * 255 * mask[i] * srcA[i]);
      }
    }
  }

  await fsp.mkdir(path.dirname(path.resolve(output)), { recursive: true });
  await sharp(Buffer.from(out), { raw: { width: w, height: h, channels: 4 } }).png().toFile(output);
  return { output, width: w, height: h };
}
