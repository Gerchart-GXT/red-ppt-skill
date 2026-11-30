// LibreOffice-based rendering for QA: pptx -> pdf -> png (PDFium WASM, no poppler needed).
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { spawnSync } from 'node:child_process';
import sharp from 'sharp';
import { PDFiumLibrary } from '@hyzyla/pdfium';
import { FONTS_DIR } from './palette.mjs';

export function findSoffice() {
  if (process.env.RED_PPT_SOFFICE && fs.existsSync(process.env.RED_PPT_SOFFICE)) return process.env.RED_PPT_SOFFICE;
  for (const n of ['soffice', 'libreoffice']) {
    const r = spawnSync('which', [n], { encoding: 'utf8' });
    if (r.status === 0 && r.stdout.trim()) return r.stdout.trim();
  }
  const base = path.join(os.homedir(), 'opt', 'lo', 'opt');
  if (fs.existsSync(base)) {
    for (const d of fs.readdirSync(base).sort().reverse()) {
      const p = path.join(base, d, 'program', 'soffice');
      if (fs.existsSync(p)) return p;
    }
  }
  return null;
}

// fontconfig file: our bundled fonts + aliases so the common deck font names resolve to bundled CJK fonts.
function fontsConf(dir) {
  const conf = path.join(dir, 'fonts.conf');
  const alias = (from, to) => `<alias binding="same"><family>${from}</family><prefer><family>${to}</family></prefer></alias>`;
  fs.writeFileSync(conf, `<?xml version="1.0"?><!DOCTYPE fontconfig SYSTEM "fonts.dtd"><fontconfig>
<dir>${FONTS_DIR}</dir><dir>/usr/share/fonts</dir><cachedir>${path.join(dir, 'cache')}</cachedir>
${alias('Microsoft YaHei', 'Noto Sans SC')}${alias('微软雅黑', 'Noto Sans SC')}${alias('思源黑体 CN Medium', 'Noto Sans SC')}
${alias('思源黑体 CN', 'Noto Sans SC')}${alias('Source Han Sans SC', 'Noto Sans SC')}${alias('SimSun', 'Noto Serif SC')}${alias('宋体', 'Noto Serif SC')}
${alias('Arial', 'Noto Sans SC')}${alias('Calibri', 'Noto Sans SC')}${alias('Inter', 'Noto Sans SC')}${alias('Roboto', 'Noto Sans SC')}
</fontconfig>`);
  return conf;
}

export function pptxToPdf(pptx, outDir) {
  const soffice = findSoffice();
  if (!soffice) throw new Error('LibreOffice not found. Set RED_PPT_SOFFICE or see references/setup.md');
  fs.mkdirSync(outDir, { recursive: true });
  const work = fs.mkdtempSync(path.join(os.tmpdir(), 'redppt-lo-'));
  const env = { ...process.env, FONTCONFIG_FILE: fontsConf(work), HOME: process.env.HOME };
  const r = spawnSync(soffice, ['--headless', '--norestore', `-env:UserInstallation=file://${path.join(work, 'profile')}`,
    '--convert-to', 'pdf', '--outdir', outDir, pptx], { env, encoding: 'utf8', timeout: 600000 });
  fs.rmSync(work, { recursive: true, force: true });
  const pdf = path.join(outDir, path.basename(pptx).replace(/\.pptx$/i, '.pdf'));
  if (!fs.existsSync(pdf)) throw new Error('LibreOffice conversion failed: ' + (r.stderr || r.stdout));
  return pdf;
}

export async function pdfToPngs(pdf, outDir, { scale = 0.7, pages = null } = {}) {
  fs.mkdirSync(outDir, { recursive: true });
  const lib = await PDFiumLibrary.init();
  const doc = await lib.loadDocument(fs.readFileSync(pdf));
  const files = [];
  let i = 0;
  for (const p of doc.pages()) {
    i++;
    if (pages && !pages.includes(i)) continue;
    const img = await p.render({ scale, render: 'bitmap', kind: 'rgba' });
    const f = path.join(outDir, `${String(i).padStart(2, '0')}.png`);
    await sharp(Buffer.from(img.data), { raw: { width: img.width, height: img.height, channels: 4 } }).png().toFile(f);
    files.push(f);
  }
  doc.destroy(); lib.destroy();
  return files;
}

export async function pptxToPngs(pptx, outDir, opts = {}) {
  const pdf = pptxToPdf(pptx, outDir);
  return pdfToPngs(pdf, outDir, opts);
}
