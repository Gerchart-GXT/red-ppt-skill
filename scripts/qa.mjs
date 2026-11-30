#!/usr/bin/env node
/**
 * Deck QA: static checks + a LibreOffice render with a labelled contact sheet.
 *
 *   node scripts/qa.mjs deck.pptx [--manifest assets/components/manifest.json]
 *                                 [--render out/qa] [--scale 0.7]
 *                                 [--json report.json] [--max-warnings N]
 *                                 [--strict-samples] [--tolerance PX] [--show N]
 *   node scripts/qa.mjs --self-test [--keep DIR]
 *
 * Exit code: 1 when any `error` finding fires (or warnings exceed
 * `--max-warnings`), 0 otherwise.
 */
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import process from 'node:process';
import sharp from 'sharp';
import { unzipSync, zipSync } from 'fflate';
import * as K from '@office-kit/pptx';
import { loadPresentationFile, savePresentationToFile } from '@office-kit/pptx/node';
import { pptxToPngs } from './lib/render.mjs';
import { DEFAULTS, runChecks } from './lib/qa-checks.mjs';

const EMU = 6350;
const DEFAULT_MANIFEST = path.join(path.dirname(new URL(import.meta.url).pathname), '..', 'assets', 'components', 'manifest.json');

const USAGE = `usage: node scripts/qa.mjs <deck.pptx> [options]
       node scripts/qa.mjs --self-test

options
  --manifest <file>    component manifest for sample-text comparison
                       (default: assets/components/manifest.json when present)
  --render <dir>       render the deck (PNG per slide + sheet.png) into <dir>
  --scale <n>          render scale relative to 72 dpi (default 0.7)
  --json <file>        write the full report as JSON
  --max-warnings <n>   fail when there are more warnings than this
  --strict-samples     leftover sample text becomes an error
  --tolerance <px>     ignore text overflow below this many px (default ${DEFAULTS.tolerancePx})
  --show <n>           findings printed per slide (default 8)
  --keep <dir>         (--self-test) keep the generated decks in <dir>
  --self-test          build decks with one break per check and assert every code fires
  -h, --help`;

function parseArgs(argv) {
  const opts = {
    deck: null,
    manifest: null,
    render: null,
    scale: 0.7,
    json: null,
    maxWarnings: null,
    strictSamples: false,
    tolerance: DEFAULTS.tolerancePx,
    show: 8,
    keep: null,
    selfTest: false,
  };
  for (let i = 0; i < argv.length; i++) {
    const arg = argv[i];
    const next = () => {
      const value = argv[++i];
      if (value === undefined) throw new Error(`${arg} needs a value`);
      return value;
    };
    const nextNumber = () => {
      const value = Number(next());
      if (!Number.isFinite(value) || value < 0) throw new Error(`${arg} needs a non-negative number`);
      return value;
    };
    switch (arg) {
      case '--manifest': opts.manifest = next(); break;
      case '--render': opts.render = next(); break;
      case '--scale': opts.scale = nextNumber() || 0.7; break;
      case '--json': opts.json = next(); break;
      case '--max-warnings': opts.maxWarnings = nextNumber(); break;
      case '--strict-samples': opts.strictSamples = true; break;
      case '--tolerance': opts.tolerance = nextNumber(); break;
      case '--show': opts.show = Math.round(nextNumber()); break;
      case '--keep': opts.keep = next(); break;
      case '--self-test': opts.selfTest = true; break;
      case '-h': case '--help': console.log(USAGE); process.exit(0); break;
      default:
        if (arg.startsWith('-')) throw new Error(`unknown option ${arg}\n\n${USAGE}`);
        if (opts.deck) throw new Error(`unexpected argument ${arg}\n\n${USAGE}`);
        opts.deck = arg;
    }
  }
  return opts;
}

// ---------------------------------------------------------------------------
// console formatting
// ---------------------------------------------------------------------------

const color = (() => {
  const on = process.stdout.isTTY && !process.env.NO_COLOR;
  const wrap = (code) => (text) => (on ? `\u001b[${code}m${text}\u001b[0m` : String(text));
  return { red: wrap('31'), yellow: wrap('33'), green: wrap('32'), gray: wrap('90'), bold: wrap('1') };
})();

const SEVERITY_COLOR = { error: color.red, warn: color.yellow, info: color.gray };

function printFindings(findings, stats, { show }) {
  console.log('');
  console.log(`${stats.slides} slides · ${stats.shapes} shapes · ${stats.notesSlides} with notes · ${stats.chars} characters of text`);

  const bySlide = new Map();
  for (const finding of findings) {
    const key = finding.slide ?? 0;
    if (!bySlide.has(key)) bySlide.set(key, []);
    bySlide.get(key).push(finding);
  }
  const slideOrder = [...bySlide.keys()].sort((a, b) => a - b);
  const codeWidth = Math.max(...findings.map((f) => f.code.length), 4);
  const sevWidth = 5;

  for (const key of slideOrder) {
    const list = bySlide.get(key);
    const errors = list.filter((f) => f.severity === 'error').length;
    const warns = list.filter((f) => f.severity === 'warn').length;
    const infos = list.length - errors - warns;
    const tally = [errors ? color.red(`${errors} error${errors === 1 ? '' : 's'}`) : '', warns ? color.yellow(`${warns} warning${warns === 1 ? '' : 's'}`) : '', infos ? color.gray(`${infos} info`) : ''].filter(Boolean).join(', ');
    console.log('');
    console.log(`${color.bold(key === 0 ? 'deck' : `slide ${key}`)} · ${tally}`);
    const ordered = [...list].sort((a, b) => a.severity.localeCompare(b.severity));
    for (const finding of ordered.slice(0, show)) {
      const sev = SEVERITY_COLOR[finding.severity](finding.severity.padEnd(sevWidth));
      const where = finding.shape ? ` ${color.gray(finding.shape)}` : '';
      console.log(`  ${sev} ${finding.code.padEnd(codeWidth)}${where} — ${finding.message}`);
    }
    if (ordered.length > show) {
      const rest = {};
      for (const finding of ordered.slice(show)) rest[finding.code] = (rest[finding.code] ?? 0) + 1;
      const summary = Object.entries(rest).map(([code, count]) => `${code}×${count}`).join(', ');
      console.log(color.gray(`  … ${ordered.length - show} more (${summary})`));
    }
  }

  console.log('');
  console.log(color.bold('by code'));
  const codes = {};
  for (const finding of findings) {
    codes[finding.code] ??= { error: 0, warn: 0, info: 0 };
    codes[finding.code][finding.severity]++;
  }
  for (const [code, counts] of Object.entries(codes).sort((a, b) => (b[1].error + b[1].warn) - (a[1].error + a[1].warn) || a[0].localeCompare(b[0]))) {
    const parts = [counts.error ? color.red(`${counts.error} error`) : '', counts.warn ? color.yellow(`${counts.warn} warn`) : '', counts.info ? color.gray(`${counts.info} info`) : ''].filter(Boolean);
    console.log(`  ${code.padEnd(codeWidth)}  ${parts.join(' · ')}`);
  }
}

// ---------------------------------------------------------------------------
// render + contact sheet
// ---------------------------------------------------------------------------

function labelSvg(width, { index, errors, warns }) {
  const badge = errors ? `#e5484d` : warns ? `#f5a524` : `#3fb950`;
  const text = errors ? `${errors}E ${warns}W` : warns ? `${warns}W` : 'ok';
  return Buffer.from(
    `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="30">
       <rect width="${width}" height="30" fill="#000" opacity="0.72"/>
       <rect x="0" y="0" width="4" height="30" fill="${badge}"/>
       <text x="12" y="21" font-family="DejaVu Sans, sans-serif" font-size="15" fill="#fff">${String(index).padStart(2, '0')}</text>
       <text x="${width - 10}" y="21" text-anchor="end" font-family="DejaVu Sans, sans-serif" font-size="13" fill="${badge}">${text}</text>
     </svg>`,
  );
}

/**
 * Labelled contact sheet of the rendered slides, `cols` across. Each tile gets a
 * header with the slide number and its finding tally so a reviewer can jump
 * straight to the broken slides.
 */
async function contactSheet(files, out, { cols = 6, tile = 480, findings = [] } = {}) {
  if (files.length === 0) return null;
  cols = Math.max(1, Math.min(cols, files.length));
  const tileH = Math.round((tile * 9) / 16);
  const gap = 8;
  const rows = Math.ceil(files.length / cols);
  const width = cols * tile + (cols + 1) * gap;
  const height = rows * (tileH + 30 + gap) + gap;
  const tiles = [];
  for (const [index, file] of files.entries()) {
    const errors = findings.filter((f) => f.slide === index + 1 && f.severity === 'error').length;
    const warns = findings.filter((f) => f.slide === index + 1 && f.severity === 'warn').length;
    const base = await sharp(file).resize(tile, tileH, { fit: 'fill' }).png().toBuffer();
    const labelled = await sharp(base).extend({ top: 30, bottom: 0, left: 0, right: 0, background: '#000' })
      .composite([{ input: labelSvg(tile, { index: index + 1, errors, warns }), top: 0, left: 0 }])
      .png().toBuffer();
    const col = index % cols;
    const row = Math.floor(index / cols);
    tiles.push({ input: labelled, left: gap + col * (tile + gap), top: gap + row * (tileH + 30 + gap) });
  }
  await sharp({ create: { width, height, channels: 3, background: '#141414' } })
    .composite(tiles)
    .png()
    .toFile(out);
  return out;
}

async function renderDeck(pptx, outDir, { scale, findings }) {
  fs.mkdirSync(outDir, { recursive: true });
  const raw = await pptxToPngs(pptx, outDir, { scale });
  const files = raw.map((file, index) => {
    const target = path.join(outDir, `slide-${String(index + 1).padStart(2, '0')}.png`);
    fs.renameSync(file, target);
    return target;
  });
  const sheet = await contactSheet(files, path.join(outDir, 'sheet.png'), { cols: 6, findings });
  return { files, sheet };
}

// ---------------------------------------------------------------------------
// self-test
// ---------------------------------------------------------------------------

const toEmu = (value) => Math.round(value * EMU);

/** cwd-relative when it stays inside the project, absolute otherwise. */
function showPath(target) {
  const rel = path.relative(process.cwd(), target);
  return rel && !rel.startsWith('..') ? rel : target;
}

function addText(slide, { x, y, w, h, text, name, size = 16, font = 'Microsoft YaHei', bold = false }) {
  const shape = K.addSlideTextBox(slide, { x: toEmu(x), y: toEmu(y), w: toEmu(w), h: toEmu(h), text, name });
  K.setShapeTextFormat(shape, { size, font, fontEastAsian: font, ...(bold ? { bold: true } : {}) });
  return shape;
}

/** 1x1 opaque PNG, enough for a picture part in the self-test. */
const PNG_1X1 = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';

function cleanDeck() {
  const pres = K.createPresentation({ size: '16:9' });
  const first = K.addBlankSlide(pres);
  addText(first, { x: 200, y: 160, w: 900, h: 110, text: '总体架构', size: 28, bold: true });
  addText(first, { x: 200, y: 320, w: 760, h: 180, text: '系统分为数据、算法与展示三层，各层之间通过接口解耦。', size: 16 });
  const second = K.addBlankSlide(pres);
  addText(second, { x: 200, y: 160, w: 900, h: 110, text: '落地节奏', size: 28, bold: true });
  addText(second, { x: 200, y: 320, w: 760, h: 240, text: '第一阶段完成底座建设，第二阶段引入模型能力，第三阶段全域推广。', size: 16 });
  K.setSlideNotes(second, '讲解三段式节奏，强调第一阶段的可复用底座。');
  return pres;
}

function brokenDeck(manifest) {
  const pres = K.createPresentation({ size: '16:9' });

  const geometry = K.addBlankSlide(pres);
  K.addSlideShape(geometry, { preset: 'rect', x: toEmu(-40), y: toEmu(300), w: toEmu(300), h: toEmu(120), name: '出界色块' });
  addText(geometry, { x: 20, y: 120, w: 360, h: 70, text: '压到安全区的文字', size: 14 });

  const overflow = K.addBlankSlide(pres);
  addText(overflow, { x: 900, y: 880, w: 170, h: 70, text: '这段文字很多很多很多，明显超出了它所在文本框的可用高度范围，必须溢出。', size: 32 });

  const overlap = K.addBlankSlide(pres);
  addText(overlap, { x: 240, y: 600, w: 420, h: 130, text: '第一块叠放文字', size: 18 });
  addText(overlap, { x: 280, y: 630, w: 420, h: 130, text: '第二块叠放文字', size: 18 });

  const samples = K.addBlankSlide(pres);
  addText(samples, { x: 1200, y: 620, w: 420, h: 70, text: '示例标题', size: 16 });
  for (const component of manifest.components) {
    for (const slot of component.slots) {
      if (slot.type !== 'text') continue;
      addText(samples, { x: 1200, y: 760, w: 420, h: 70, text: slot.sample, size: 16 });
    }
  }

  const fonts = K.addBlankSlide(pres);
  addText(fonts, { x: 200, y: 700, w: 520, h: 60, text: '偏小字号', size: 10 });
  addText(fonts, { x: 200, y: 790, w: 520, h: 60, text: '过小字号', size: 8 });
  addText(fonts, { x: 800, y: 700, w: 520, h: 60, text: 'Comic sans', size: 14, font: 'Comic Sans MS' });

  const picture = K.addBlankSlide(pres);
  K.addSlideImage(picture, Buffer.from(PNG_1X1, 'base64'), { x: toEmu(1300), y: toEmu(220), w: toEmu(240), h: toEmu(240), name: '无替代文本图片' });

  const slots = K.addBlankSlide(pres);
  addText(slots, { x: 200, y: 500, w: 420, h: 80, text: '', size: 16, name: 'slot:s01' });

  const dense = K.addBlankSlide(pres);
  addText(dense, { x: 200, y: 240, w: 1400, h: 520, text: '文字密度测试。'.repeat(80), size: 12 });

  return pres;
}

/** Duplicates one shape id in slide 1 so `validatePresentation` reports it. */
function duplicateShapeId(bytes) {
  const zip = unzipSync(new Uint8Array(bytes));
  const name = Object.keys(zip).find((entry) => /^ppt\/slides\/slide1\.xml$/.test(entry));
  if (!name) throw new Error('self-test: no slide1.xml in the generated deck');
  const xml = new TextDecoder().decode(zip[name]);
  const ids = [...xml.matchAll(/<p:cNvPr id="(\d+)"/g)].map((match) => match[1]);
  const [first, second] = ids.filter((id, index) => ids.indexOf(id) === index && Number(id) > 1);
  if (!first || !second) throw new Error('self-test: not enough shape ids to duplicate');
  const patched = xml.split(`<p:cNvPr id="${second}"`).join(`<p:cNvPr id="${first}"`);
  zip[name] = new TextEncoder().encode(patched);
  return zipSync(zip);
}

const SELF_TEST_CODES = [
  'pres.invalid',
  'shape.off-canvas',
  'shape.outside-safe',
  'text.overflow',
  'text.overlap',
  'text.sample',
  'font.small',
  'font.too-small',
  'font.family',
  'picture.no-alt',
  'slot.empty',
  'slide.dense',
];

async function selfTest({ keep }) {
  const dir = keep ? path.resolve(keep) : fs.mkdtempSync(path.join(os.tmpdir(), 'redppt-qa-'));
  fs.mkdirSync(dir, { recursive: true });
  const manifest = {
    version: 1,
    canvas: { w: 1920, h: 1080 },
    components: [
      { id: 'c01-selftest', name: '自检组件', sourceIndex: 1, slots: [{ key: 's01', type: 'text', role: 'heading', sample: '关键指标' }] },
    ],
  };

  const cleanPath = path.join(dir, 'self-test-clean.pptx');
  const brokenPath = path.join(dir, 'self-test-broken.pptx');
  await savePresentationToFile(cleanDeck(), cleanPath);

  const broken = brokenDeck(manifest);
  const brokenBytes = await K.savePresentation(broken);
  fs.writeFileSync(brokenPath, brokenBytes);
  const invalidBytes = duplicateShapeId(brokenBytes);
  fs.writeFileSync(path.join(dir, 'self-test-invalid.pptx'), invalidBytes);
  const invalidPres = await K.loadPresentation(new Uint8Array(invalidBytes));

  const brokenRun = runChecks(invalidPres, { manifest });
  const cleanRun = runChecks(await loadPresentationFile(cleanPath), { manifest });
  const strictRun = runChecks(invalidPres, { manifest, strictSamples: true, skipAudit: true });

  const fired = new Set(brokenRun.findings.map((finding) => finding.code));
  const rows = SELF_TEST_CODES.map((code) => ({ code, ok: fired.has(code), count: brokenRun.stats.codes[code] ?? 0 }));
  const cleanErrors = cleanRun.findings.filter((finding) => finding.severity === 'error');
  const cleanWarns = cleanRun.findings.filter((finding) => finding.severity === 'warn');
  const strictOk = strictRun.findings.some((finding) => finding.code === 'text.sample' && finding.severity === 'error');

  const width = Math.max(...rows.map((row) => row.code.length));
  console.log(`self-test · ${dir}`);
  for (const row of rows) {
    console.log(`  ${row.ok ? color.green('PASS') : color.red('FAIL')}  ${row.code.padEnd(width)}  ${row.count} finding${row.count === 1 ? '' : 's'}`);
  }
  console.log(`  ${cleanErrors.length === 0 ? color.green('PASS') : color.red('FAIL')}  clean deck: ${cleanErrors.length} errors, ${cleanWarns.length} warnings`);
  console.log(`  ${strictOk ? color.green('PASS') : color.red('FAIL')}  --strict-samples promotes sample text to an error`);
  for (const finding of [...cleanErrors, ...cleanWarns].slice(0, 10)) {
    console.log(`        clean deck ${finding.severity}: ${finding.code} slide ${finding.slide} ${finding.shape ?? ''} — ${finding.message}`);
  }
  const pass = rows.every((row) => row.ok) && cleanErrors.length === 0 && cleanWarns.length === 0 && strictOk;
  console.log(pass ? color.green('self-test passed') : color.red('self-test failed'));
  if (!keep) fs.rmSync(dir, { recursive: true, force: true });
  return pass ? 0 : 1;
}

// ---------------------------------------------------------------------------
// main
// ---------------------------------------------------------------------------

async function main() {
  let opts;
  try {
    opts = parseArgs(process.argv.slice(2));
  } catch (error) {
    console.error(String(error.message));
    return 2;
  }
  if (opts.selfTest) return selfTest({ keep: opts.keep });
  if (!opts.deck) {
    console.error(USAGE);
    return 2;
  }

  const manifestPath = opts.manifest ?? (fs.existsSync(DEFAULT_MANIFEST) ? DEFAULT_MANIFEST : null);
  const manifest = manifestPath ? JSON.parse(fs.readFileSync(manifestPath, 'utf8')) : null;
  let pres;
  try {
    pres = await loadPresentationFile(opts.deck);
  } catch (error) {
    console.error(`${color.red('qa:')} cannot read ${opts.deck}: ${error.message}`);
    return 2;
  }
  const started = Date.now();
  const { findings, stats } = runChecks(pres, {
    manifest,
    strictSamples: opts.strictSamples,
    tolerancePx: opts.tolerance,
  });

  console.log(color.bold(`qa · ${showPath(opts.deck)}`) + color.gray(` (${Date.now() - started} ms)`));
  if (manifestPath) console.log(color.gray(`manifest · ${showPath(manifestPath)}`));
  printFindings(findings, stats, { show: opts.show });

  if (opts.render) {
    const { files, sheet } = await renderDeck(opts.deck, opts.render, { scale: opts.scale, findings });
    console.log('');
    console.log(`${files.length} slide PNG${files.length === 1 ? '' : 's'} → ${showPath(opts.render)}/`);
    if (sheet) console.log(`contact sheet → ${showPath(sheet)}`);
  }

  let verdict = stats.counts.error > 0 ? 'fail' : 'pass';
  if (verdict === 'pass' && opts.maxWarnings !== null && stats.counts.warn > opts.maxWarnings) {
    verdict = 'fail';
    console.log('');
    console.log(color.red(`warnings ${stats.counts.warn} exceed --max-warnings ${opts.maxWarnings}`));
  }

  if (opts.json) {
    fs.mkdirSync(path.dirname(path.resolve(opts.json)), { recursive: true });
    fs.writeFileSync(opts.json, `${JSON.stringify({
      file: opts.deck,
      generatedAt: new Date().toISOString(),
      verdict,
      counts: stats.counts,
      stats: { ...stats, perSlide: stats.perSlide },
      findings,
    }, null, 2)}\n`);
    console.log(`report → ${showPath(opts.json)}`);
  }

  const line = `${stats.counts.error} error${stats.counts.error === 1 ? '' : 's'}, ${stats.counts.warn} warning${stats.counts.warn === 1 ? '' : 's'}, ${stats.counts.info} info on ${stats.slides} slides`;
  console.log('');
  console.log((verdict === 'pass' ? color.green(`QA: ${line} — pass`) : color.red(`QA: ${line} — fail`)));
  return verdict === 'pass' ? 0 : 1;
}

process.exitCode = await main();
