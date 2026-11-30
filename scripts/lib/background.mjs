/**
 * Red lacquer frame + warm paper background renderer.
 *
 * The base plate (frame, paper fibre/grain/vignette, inner shadows, gold hair
 * line, four corner ornaments) is fixed. Decoration is pluggable:
 *   - motif line-art from assets/motifs (any id in index.json)
 *   - a ribbon band on either side
 *   - raster overlays (illustrations) with optional tint
 *
 * Everything is authored in a 1920x1080 space and rendered at the requested
 * width so the SVG stays vector-crisp at any output size.
 */
import fs from 'node:fs';
import fsp from 'node:fs/promises';
import path from 'node:path';
import { Resvg } from '@resvg/resvg-js';
import sharp from 'sharp';
import { PALETTE, CANVAS, FONT_FILES, MOTIFS_DIR } from './palette.mjs';

const { red500, red600, red700, red800, red900, red950, gold, gold2, ivory, navy } = PALETTE;
const W = CANVAS.w;
const H = CANVAS.h;
const F = CANVAS.frame;

/** Anchor ids accepted by motif and overlay placement. */
export const MOTIF_ANCHORS = Object.freeze({
  bl: 'bottom-left corner',
  br: 'bottom-right corner',
  tl: 'top-left corner',
  tr: 'top-right corner',
  cl: 'left edge, vertically centred',
  cr: 'right edge, vertically centred',
  bc: 'bottom edge, horizontally centred',
  tc: 'top edge, horizontally centred',
  c: 'centre of the panel',
});

const CORNER_OFFSET = 0.44;
const EDGE_OFFSET = 0.05;

/** Default slots used when the caller supplies plain motif ids. */
const MOTIF_SLOTS = [
  { anchor: 'bl', opacity: 0.09 },
  { anchor: 'tr', opacity: 0.06 },
  { anchor: 'br', opacity: 0.07 },
  { anchor: 'cl', opacity: 0.055 },
];

const MAX_MOTIFS = 4;

function defs(overlayFilters) {
  return `
<defs>
  <linearGradient id="frame" x1="0" y1="0" x2="1" y2="1">
    <stop offset="0" stop-color="${red500}"/><stop offset=".2" stop-color="${red600}"/>
    <stop offset=".55" stop-color="${red700}"/><stop offset=".85" stop-color="${red800}"/><stop offset="1" stop-color="${red900}"/>
  </linearGradient>
  <linearGradient id="frameTop" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#fff" stop-opacity=".28"/><stop offset="1" stop-color="#fff" stop-opacity="0"/></linearGradient>
  <linearGradient id="frameBottom" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#000" stop-opacity="0"/><stop offset="1" stop-color="#000" stop-opacity=".4"/></linearGradient>
  <radialGradient id="vignette" cx=".5" cy=".42" r=".78"><stop offset=".5" stop-color="${red900}" stop-opacity="0"/><stop offset=".82" stop-color="${red900}" stop-opacity=".04"/><stop offset="1" stop-color="${red900}" stop-opacity=".10"/></radialGradient>
  <linearGradient id="innerTop" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#2A0506" stop-opacity=".26"/><stop offset="1" stop-color="#2A0506" stop-opacity="0"/></linearGradient>
  <linearGradient id="innerBottom" x1="0" y1="1" x2="0" y2="0"><stop offset="0" stop-color="#2A0506" stop-opacity=".20"/><stop offset="1" stop-color="#2A0506" stop-opacity="0"/></linearGradient>
  <linearGradient id="innerLeft" x1="0" y1="0" x2="1" y2="0"><stop offset="0" stop-color="#2A0506" stop-opacity=".24"/><stop offset="1" stop-color="#2A0506" stop-opacity="0"/></linearGradient>
  <linearGradient id="innerRight" x1="1" y1="0" x2="0" y2="0"><stop offset="0" stop-color="#2A0506" stop-opacity=".24"/><stop offset="1" stop-color="#2A0506" stop-opacity="0"/></linearGradient>
  <linearGradient id="goldLine" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stop-color="${gold2}"/><stop offset=".45" stop-color="${gold}"/><stop offset="1" stop-color="#8C6B12"/></linearGradient>
  <linearGradient id="ribbonFill" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stop-color="${red500}" stop-opacity=".10"/><stop offset=".5" stop-color="${red600}" stop-opacity=".07"/><stop offset="1" stop-color="${red700}" stop-opacity=".04"/></linearGradient>
  <filter id="grain" x="0" y="0" width="100%" height="100%"><feTurbulence type="fractalNoise" baseFrequency=".82" numOctaves="4" stitchTiles="stitch" result="n"/><feColorMatrix in="n" type="saturate" values="0"/><feComponentTransfer><feFuncA type="linear" slope=".07"/></feComponentTransfer></filter>
  <pattern id="fiber" width="7" height="7" patternUnits="userSpaceOnUse"><path d="M0 0H7" stroke="${red900}" stroke-opacity=".022" stroke-width=".6"/><path d="M0 3.5H7" stroke="${gold}" stroke-opacity=".014" stroke-width=".45"/></pattern>
  <clipPath id="panel"><rect x="${F}" y="${F}" width="${W - 2 * F}" height="${H - 2 * F}"/></clipPath>
  ${overlayFilters.join('\n  ')}
</defs>`;
}

function corner(x, y, sx, sy) {
  return `<g transform="translate(${x} ${y}) scale(${sx} ${sy})" fill="none" stroke="url(#goldLine)" stroke-opacity=".52" stroke-width="2.2"><path d="M0 84V0H84"/><path d="M11 73V11H73"/><path d="M22 62V22H62"/><path d="M33 51V33H51"/></g>`;
}

function frame() {
  return `
<rect width="${W}" height="${H}" fill="${red950}"/>
<rect x="4" y="4" width="${W - 8}" height="${H - 8}" fill="url(#frame)"/>
<rect x="4" y="4" width="${W - 8}" height="14" fill="url(#frameTop)"/>
<rect x="4" y="${H - 18}" width="${W - 8}" height="14" fill="url(#frameBottom)"/>
<rect x="4" y="4" width="9" height="${H - 8}" fill="url(#frameTop)" opacity=".5"/>
<rect x="${W - 13}" y="4" width="9" height="${H - 8}" fill="url(#frameBottom)" opacity=".5"/>
<rect x="${F}" y="${F}" width="${W - 2 * F}" height="${H - 2 * F}" fill="${ivory}"/>
<rect x="${F}" y="${F}" width="${W - 2 * F}" height="${H - 2 * F}" fill="url(#fiber)"/>
<rect x="${F}" y="${F}" width="${W - 2 * F}" height="${H - 2 * F}" filter="url(#grain)"/>
<rect x="${F}" y="${F}" width="${W - 2 * F}" height="${H - 2 * F}" fill="url(#vignette)"/>
<rect x="${F}" y="${F}" width="${W - 2 * F}" height="${H - 2 * F}" fill="none" stroke="#fff" stroke-opacity=".26" stroke-width="1.2"/>
<rect x="${F + 4}" y="${F + 4}" width="${W - 2 * F - 8}" height="${H - 2 * F - 8}" fill="none" stroke="url(#goldLine)" stroke-opacity=".82" stroke-width="1.4"/>
<rect x="${F}" y="${F}" width="${W - 2 * F}" height="26" fill="url(#innerTop)"/>
<rect x="${F}" y="${H - F - 26}" width="${W - 2 * F}" height="26" fill="url(#innerBottom)"/>
<rect x="${F}" y="${F}" width="26" height="${H - 2 * F}" fill="url(#innerLeft)"/>
<rect x="${W - F - 26}" y="${F}" width="26" height="${H - 2 * F}" fill="url(#innerRight)"/>
${corner(F + 14, F + 14, 1, 1)}${corner(W - F - 14, F + 14, -1, 1)}${corner(F + 14, H - F - 14, 1, -1)}${corner(W - F - 14, H - F - 14, -1, -1)}`;
}

function ribbon(side) {
  const mirror = side === 'left';
  return `
<g clip-path="url(#panel)">
  <g${mirror ? ` transform="translate(${W} 0) scale(-1 1)"` : ''}>
    <path d="M1528 -40 C1592 180 1452 330 1524 520 C1596 710 1740 780 1688 970 C1668 1040 1628 1080 1608 1120 L1660 1120 C1680 1080 1720 1040 1740 970 C1792 780 1648 710 1576 520 C1504 330 1644 180 1580 -40 Z" fill="url(#ribbonFill)" stroke="${red600}" stroke-opacity=".10" stroke-width="1.2"/>
    <path d="M1560 -40 C1624 180 1484 330 1556 520 C1628 710 1772 780 1720 970 C1700 1040 1660 1080 1640 1120" fill="none" stroke="${gold}" stroke-opacity=".10" stroke-width="1.4"/>
    <g opacity=".08" fill="none" stroke="${gold}" stroke-width="2.2"><circle cx="1704" cy="312" r="78"/><circle cx="1704" cy="312" r="90"/><path d="M1704 234 A78 78 0 0 1 1782 312"/></g>
  </g>
</g>`;
}

/** Read the inner content of a motif SVG and turn its root into a paint group. */
function motifBody(file, color) {
  const raw = fs.readFileSync(file, 'utf8');
  const open = raw.match(/<svg\b[^>]*>/i);
  if (!open) throw new Error(`motif is not svg: ${file}`);
  const attrs = open[0]
    .replace(/^<svg\b/i, '')
    .replace(/>$/, '')
    .replace(/\s(?:viewBox|xmlns(?::\w+)?|width|height|version|preserveAspectRatio|x|y)\s*=\s*("[^"]*"|'[^']*')/gi, '')
    .trim();
  const inner = raw
    .slice(open.index + open[0].length)
    .replace(/<\/svg>\s*$/i, '')
    .replace(/currentColor/g, color);
  return `<g ${attrs}>${inner}</g>`;
}

function anchorPoint(anchor, size, bleed) {
  const s = size;
  const out = bleed * s;
  // base centre for each anchor and the direction that bleeds off the panel
  const spots = {
    tl: [F + CORNER_OFFSET * s, F + CORNER_OFFSET * s, -1, -1],
    tr: [W - F - CORNER_OFFSET * s, F + CORNER_OFFSET * s, 1, -1],
    br: [W - F - CORNER_OFFSET * s, H - F - CORNER_OFFSET * s, 1, 1],
    bl: [F + CORNER_OFFSET * s, H - F - CORNER_OFFSET * s, -1, 1],
    cl: [F + EDGE_OFFSET * s, H / 2, -1, 0],
    cr: [W - F - EDGE_OFFSET * s, H / 2, 1, 0],
    tc: [W / 2, F + EDGE_OFFSET * s, 0, -1],
    bc: [W / 2, H - F - EDGE_OFFSET * s, 0, 1],
    c: [W / 2, H / 2, 0, 0],
  };
  const [bx, by, dx, dy] = spots[anchor] || spots.bl;
  return [bx + dx * out, by + dy * out];
}

function motifLayer(motifs) {
  if (!motifs.length) return '';
  const parts = motifs.map((m, i) => {
    const slot = MOTIF_SLOTS[i] || MOTIF_SLOTS[MOTIF_SLOTS.length - 1];
    const id = typeof m === 'string' ? m : m.id;
    if (!id) return '';
    const file = path.join(MOTIFS_DIR, `${id}.svg`);
    if (!fs.existsSync(file)) {
      console.warn(`[background] motif not found, skipped: ${id}`);
      return '';
    }
    const size = Number.isFinite(m.scale) && m.scale > 0 ? m.scale : 560;
    const opacity = Number.isFinite(m.opacity) ? m.opacity : slot.opacity;
    const color = m.color || navy;
    const rotate = Number.isFinite(m.rotate) ? m.rotate : 0;
    const anchor = MOTIF_ANCHORS[m.anchor] ? m.anchor : slot.anchor;
    const bleed = m.bleed === undefined ? 0 : Number(m.bleed) || 0;
    const [cx, cy] = anchorPoint(anchor, size, bleed);
    const k = size / 600;
    const body = motifBody(file, color);
    return `<g clip-path="url(#panel)" opacity="${opacity}"><g transform="translate(${cx.toFixed(2)} ${cy.toFixed(2)}) rotate(${rotate}) scale(${k.toFixed(4)}) translate(-300 -300)">${body}</g></g>`;
  });
  return parts.filter(Boolean).join('\n');
}

function tintMatrix(hex) {
  const clean = String(hex).replace('#', '');
  if (!/^[0-9a-f]{6}$/i.test(clean)) throw new Error(`invalid tint: ${hex}`);
  const r = parseInt(clean.slice(0, 2), 16) / 255;
  const g = parseInt(clean.slice(2, 4), 16) / 255;
  const b = parseInt(clean.slice(4, 6), 16) / 255;
  return [0.2126 * r, 0.7152 * r, 0.0722 * r, 0, 0, 0.2126 * g, 0.7152 * g, 0.0722 * g, 0, 0, 0.2126 * b, 0.7152 * b, 0.0722 * b, 0, 0, 0, 0, 0, 1, 0]
    .map((n) => Number(n.toFixed(4)))
    .join(' ');
}

const MIME = { '.png': 'image/png', '.jpg': 'image/jpeg', '.jpeg': 'image/jpeg', '.webp': 'image/webp' };

async function overlayLayer(overlays) {
  if (!overlays.length) return { svg: '', filters: [] };
  const filters = [];
  const parts = [];
  for (let i = 0; i < overlays.length; i += 1) {
    const ov = overlays[i];
    if (!ov || !ov.image) continue;
    const abs = path.resolve(ov.image);
    if (!fs.existsSync(abs)) {
      console.warn(`[background] overlay not found, skipped: ${ov.image}`);
      continue;
    }
    let buf = await fsp.readFile(abs);
    let ext = path.extname(abs).toLowerCase();
    if (!MIME[ext]) {
      buf = await sharp(buf).png().toBuffer();
      ext = '.png';
    }
    const meta = await sharp(buf).metadata();
    const width = Number.isFinite(ov.width) && ov.width > 0 ? ov.width : 520;
    const height = (meta.height && meta.width ? meta.height / meta.width : 1) * width;
    const anchor = MOTIF_ANCHORS[ov.anchor] ? ov.anchor : 'br';
    const margin = 48;
    let x;
    let y;
    switch (anchor) {
      case 'tl': x = F + margin; y = F + margin; break;
      case 'tr': x = W - F - margin - width; y = F + margin; break;
      case 'bl': x = F + margin; y = H - F - margin - height; break;
      case 'br': x = W - F - margin - width; y = H - F - margin - height; break;
      case 'cl': x = F + margin; y = (H - height) / 2; break;
      case 'cr': x = W - F - margin - width; y = (H - height) / 2; break;
      case 'tc': x = (W - width) / 2; y = F + margin; break;
      case 'bc': x = (W - width) / 2; y = H - F - margin - height; break;
      case 'c':
      default: x = (W - width) / 2; y = (H - height) / 2; break;
    }
    let filter = '';
    if (ov.tint) {
      const fid = `overlayTint${i}`;
      filters.push(`<filter id="${fid}" color-interpolation-filters="sRGB"><feColorMatrix type="matrix" values="${tintMatrix(ov.tint)}"/></filter>`);
      filter = ` filter="url(#${fid})"`;
    }
    const opacity = Number.isFinite(ov.opacity) ? ov.opacity : 0.9;
    const href = `data:${MIME[ext]};base64,${buf.toString('base64')}`;
    parts.push(`<image href="${href}" x="${x.toFixed(2)}" y="${y.toFixed(2)}" width="${width.toFixed(2)}" height="${height.toFixed(2)}" opacity="${opacity}" preserveAspectRatio="xMidYMid meet"${filter} clip-path="url(#panel)"/>`);
  }
  return { svg: parts.join('\n'), filters };
}

function normaliseMotifs(spec) {
  const motifs = Array.isArray(spec.motifs) ? spec.motifs : [];
  return motifs
    .map((m) => (typeof m === 'string' ? { id: m } : m))
    .filter((m) => m && m.id)
    .slice(0, MAX_MOTIFS);
}

/**
 * Render a background plate.
 * @param {object} spec preset/ribbon/ribbonSide/motifs/overlays (or {image})
 * @param {string} outPath destination PNG path
 * @param {{width?:number}} options output width in px (height follows 16:9)
 * @returns {Promise<string>} outPath
 */
export async function renderBackground(inputSpec = {}, outPath, options = {}) {
  const spec = inputSpec || {};
  const width = Math.max(320, Math.round(options.width || CANVAS.w));
  const height = Math.round((width * H) / W);
  await fsp.mkdir(path.dirname(path.resolve(outPath)), { recursive: true });

  if (spec && spec.image) {
    const buf = await sharp(path.resolve(spec.image))
      .resize({ width, fit: 'inside', withoutEnlargement: false })
      .png()
      .toBuffer();
    await fsp.writeFile(outPath, buf);
    return outPath;
  }

  const preset = spec.preset || 'balanced';
  const useRibbon = spec.ribbon === undefined ? preset !== 'minimal' : Boolean(spec.ribbon);
  const ribbonSide = spec.ribbonSide === 'left' ? 'left' : 'right';
  const motifs = normaliseMotifs({ ...spec, preset });
  const overlays = Array.isArray(spec.overlays) ? spec.overlays : [];

  const over = await overlayLayer(overlays);

  const svg = `<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink" width="${width}" height="${height}" viewBox="0 0 ${W} ${H}">${defs(over.filters)}${frame()}
${motifLayer(motifs)}
${useRibbon ? ribbon(ribbonSide) : ''}
${over.svg}
</svg>`;

  const resvg = new Resvg(svg, {
    font: { fontFiles: [...FONT_FILES], loadSystemFonts: false, defaultFontFamily: 'Noto Sans SC' },
    background: PALETTE.red950,
  });
  await fsp.writeFile(outPath, resvg.render().asPng());
  return outPath;
}

/**
 * Motifs available on disk. Uses index.json when present, otherwise derives
 * entries from the svg filenames so the tool keeps working while the library
 * is still being authored.
 */
export function listMotifs() {
  const indexPath = path.join(MOTIFS_DIR, 'index.json');
  if (fs.existsSync(indexPath)) {
    try {
      const parsed = JSON.parse(fs.readFileSync(indexPath, 'utf8'));
      const entries = Array.isArray(parsed) ? parsed : parsed.motifs;
      if (Array.isArray(entries)) {
        return entries
          .filter((m) => m && m.id && fs.existsSync(path.join(MOTIFS_DIR, `${m.id}.svg`)))
          .map((m) => ({
            id: m.id,
            name: m.name || m.id,
            tags: Array.isArray(m.tags) ? m.tags : [],
            description: m.description || '',
            anchor: m.anchor || 'corner',
          }));
      }
    } catch (err) {
      console.warn(`[background] unreadable motif index: ${err.message}`);
    }
  }
  if (!fs.existsSync(MOTIFS_DIR)) return [];
  return fs
    .readdirSync(MOTIFS_DIR)
    .filter((f) => f.toLowerCase().endsWith('.svg') && !f.startsWith('_'))
    .sort()
    .map((f) => {
      const id = f.replace(/\.svg$/i, '');
      return { id, name: id, tags: [], description: '', anchor: 'corner' };
    });
}
