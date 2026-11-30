#!/usr/bin/env node
/**
 * Build a deck from content.json.
 *
 *   node scripts/build.mjs content.json --out out/deck.pptx [--images dir]
 *        [--strict] [--fit] [--report out/report.json]
 *
 * Pass 1 renders the deck with illustration placeholders and writes
 * `<images dir>/manifest.json` + `PROMPTS.md`; drop the generated artwork into
 * that directory and run the same command again (pass 2) to place it.
 */
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { BuildError, buildDeck } from './lib/build-core.mjs';

const HERE = path.dirname(fileURLToPath(import.meta.url));

const USAGE = `usage: node scripts/build.mjs <content.json> [options]

  --out <file>       destination .pptx (default out/deck.pptx)
  --images <dir>     illustration directory to read (pass 2) and to write the
                     manifest/prompts into (default <out dir>/images)
  --strict           unfilled non-optional component slots are errors
  --fit              shrink over-long slot text by up to two steps
  --report <file>    also write the build report as JSON
  -h, --help         this text
`;

function parseArgs(argv) {
  const opts = { content: null, out: 'out/deck.pptx', images: null, strict: false, fit: false, report: null };
  for (let i = 0; i < argv.length; i += 1) {
    const arg = argv[i];
    const next = () => {
      const value = argv[i + 1];
      if (value === undefined || value.startsWith('--')) throw new Error(`${arg} needs a value`);
      i += 1;
      return value;
    };
    switch (arg) {
      case '-h':
      case '--help':
        opts.help = true;
        break;
      case '--out':
        opts.out = next();
        break;
      case '--images':
        opts.images = next();
        break;
      case '--report':
        opts.report = next();
        break;
      case '--strict':
        opts.strict = true;
        break;
      case '--fit':
        opts.fit = true;
        break;
      default:
        if (arg.startsWith('-')) throw new Error(`unknown option ${arg}`);
        if (opts.content) throw new Error(`unexpected argument ${arg}`);
        opts.content = arg;
    }
  }
  return opts;
}

function fmtBytes(n) {
  if (n > 1024 * 1024) return `${(n / (1024 * 1024)).toFixed(2)} MB`;
  return `${Math.round(n / 1024)} kB`;
}

function printReport(report, opts) {
  const lines = [];
  lines.push(`deck      ${report.out}`);
  const size = fs.existsSync(report.out) ? fmtBytes(fs.statSync(report.out).size) : 'not written';
  lines.push(`slides    ${report.slides} (${size}, ${report.mediaParts} media parts)`);
  const plates = new Set(report.backgrounds.map((b) => b.key));
  const supplied = report.backgrounds.some((b) => b.supplied);
  lines.push(`plates    ${plates.size} background${plates.size === 1 ? '' : 's'} shared across ${report.backgrounds.length} slides${supplied ? ' (supplied image)' : ''}`);
  if (report.components.length) {
    lines.push(`components ${report.components.length} (${report.components.map((c) => c.id).join(', ')})`);
  }
  if (report.images.dir) {
    lines.push(`images    ${report.images.inserted.length} placed, ${report.missingImages.length} missing — ${report.images.dir}`);
    if (report.images.manifest) lines.push(`          manifest ${report.images.manifest}`);
    if (report.images.prompts) lines.push(`          prompts  ${report.images.prompts}`);
  }
  if (report.missingImages.length) {
    lines.push('missing illustrations (placeholders kept):');
    for (const miss of report.missingImages) {
      lines.push(`  slide ${String(miss.slide).padStart(2, '0')}  ${miss.id} -> ${path.basename(miss.file)}`);
    }
  }
  const media = report.media || { photos: [], videos: [] };
  if (media.photos.length || media.videos.length) {
    const photoBytes = media.photos.reduce((sum, p) => sum + (p.width * p.height), 0);
    lines.push(`media     ${media.photos.length} photos, ${media.videos.length} videos (poster frames extracted)`);
    for (const clip of media.videos) {
      lines.push(`          video ${path.basename(clip.file)} — ${(clip.bytes / 1048576).toFixed(1)} MB, ${clip.width}x${clip.height}`);
    }
    if (photoBytes === 0 && !media.photos.length) lines.push('          (no photos)');
  }
  if (report.missingMedia && report.missingMedia.length) {
    lines.push('missing media (placeholder frames kept):');
    for (const miss of report.missingMedia) lines.push(`  ${miss.kind}  ${miss.file}`);
  }
  if (report.overLength.length) {
    lines.push('over-length slots:');
    for (const over of report.overLength) {
      lines.push(`  slide ${String(over.slide).padStart(2, '0')}  ${over.component} ${over.key}: ${over.chars} chars (max ${over.maxChars})`);
    }
  }
  if (report.warnings.length) {
    lines.push(`warnings (${report.warnings.length}):`);
    for (const warn of report.warnings.slice(0, 40)) {
      lines.push(`  ${warn.slide ? `slide ${String(warn.slide).padStart(2, '0')}` : 'meta   '}  ${warn.message}`);
    }
    if (report.warnings.length > 40) lines.push(`  ... ${report.warnings.length - 40} more (see --report for all)`);
  } else {
    lines.push('warnings  none');
  }
  if (report.errors.length) {
    lines.push(`errors (${report.errors.length}):`);
    for (const err of report.errors) {
      lines.push(`  ${err.slide ? `slide ${String(err.slide).padStart(2, '0')}` : 'meta   '}  ${err.message}`);
    }
  }
  console.log(lines.join('\n'));
}

async function main() {
  let opts;
  try {
    opts = parseArgs(process.argv.slice(2));
  } catch (err) {
    console.error(`build: ${err.message}\n\n${USAGE}`);
    process.exit(2);
  }
  if (opts.help) {
    process.stdout.write(USAGE);
    return 0;
  }
  if (!opts.content) {
    console.error(`build: content.json is required\n\n${USAGE}`);
    return 2;
  }

  const contentPath = path.resolve(opts.content);
  let content;
  try {
    content = JSON.parse(fs.readFileSync(contentPath, 'utf8'));
  } catch (err) {
    console.error(`build: cannot read ${contentPath}: ${err.message}`);
    return 2;
  }

  const report = {
    out: path.resolve(opts.out),
    slides: 0, warnings: [], errors: [], missingImages: [], overLength: [],
    components: [], images: { dir: null, manifest: null, prompts: null, inserted: [] },
    backgrounds: [], mediaParts: 0,
  };

  try {
    const result = await buildDeck(content, {
      out: opts.out,
      contentDir: path.dirname(contentPath),
      images: opts.images,
      strict: opts.strict,
      fit: opts.fit,
    });
    Object.assign(report, result);
    printReport(report, opts);
    if (opts.report) {
      fs.mkdirSync(path.dirname(path.resolve(opts.report)), { recursive: true });
      fs.writeFileSync(path.resolve(opts.report), `${JSON.stringify(report, null, 2)}\n`);
    }
    return 0;
  } catch (err) {
    if (err instanceof BuildError) {
      report.errors = err.issues;
      console.error(`build failed: ${err.message}`);
      for (const issue of err.issues) {
        console.error(`  ${issue.slide ? `slide ${String(issue.slide).padStart(2, '0')}` : 'meta   '}  ${issue.message}`);
      }
      if (opts.report) {
        fs.mkdirSync(path.dirname(path.resolve(opts.report)), { recursive: true });
        fs.writeFileSync(path.resolve(opts.report), `${JSON.stringify(report, null, 2)}\n`);
      }
      return 1;
    }
    console.error(`build failed: ${err && err.stack ? err.stack : err}`);
    return 2;
  }
}

main().then((code) => {
  process.exitCode = code;
});
