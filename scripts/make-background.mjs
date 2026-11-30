#!/usr/bin/env node
/**
 * CLI for rendering a background plate.
 *
 *   node scripts/make-background.mjs --out out/bg.png --preset balanced \
 *        --motifs circuit-chip,sonar-rings [--ribbon-side left] [--width 2560]
 */
import path from 'node:path';
import { renderBackground } from './lib/background.mjs';

function parseArgs(argv) {
  const opts = { out: 'out/background.png', preset: 'balanced', width: 1920 };
  for (let i = 0; i < argv.length; i += 1) {
    const arg = argv[i];
    const next = () => {
      const v = argv[i + 1];
      if (v === undefined || v.startsWith('--')) throw new Error(`missing value for ${arg}`);
      i += 1;
      return v;
    };
    switch (arg) {
      case '--out': opts.out = next(); break;
      case '--preset': opts.preset = next(); break;
      case '--width': opts.width = Number(next()); break;
      case '--motifs': opts.motifs = next().split(',').map((s) => s.trim()).filter(Boolean); break;
      case '--motif': (opts.motifs ||= []).push(next()); break;
      case '--ribbon-side': opts.ribbonSide = next(); break;
      case '--ribbon': opts.ribbon = true; break;
      case '--no-ribbon': opts.ribbon = false; break;
      case '--image': opts.image = next(); break;
      case '--help':
      case '-h':
        opts.help = true;
        break;
      default:
        throw new Error(`unknown argument: ${arg}`);
    }
  }
  return opts;
}

const HELP = `Usage: node scripts/make-background.mjs [options]

  --out <file>          output PNG (default out/background.png)
  --preset <name>       balanced | minimal | ribbon-only (default balanced)
  --motifs <a,b,c>      comma separated motif ids (max 4)
  --motif <id>          add one motif id (repeatable)
  --ribbon-side <side>  right | left (default right)
  --ribbon/--no-ribbon  force the ribbon band on or off
  --width <px>          output width, height follows 16:9 (default 1920)
  --image <file>        reuse a ready PNG as the plate instead of rendering
`;

async function main() {
  const opts = parseArgs(process.argv.slice(2));
  if (opts.help) {
    process.stdout.write(HELP);
    return;
  }
  if (!['balanced', 'minimal', 'ribbon-only'].includes(opts.preset)) {
    throw new Error(`unknown preset: ${opts.preset} (balanced | minimal | ribbon-only)`);
  }
  const out = path.resolve(opts.out);
  await renderBackground(
    {
      preset: opts.preset,
      ribbon: opts.ribbon,
      ribbonSide: opts.ribbonSide,
      motifs: opts.motifs || [],
      image: opts.image,
    },
    out,
    { width: opts.width },
  );
  process.stdout.write(`${out}\n`);
}

main().catch((err) => {
  console.error(`make-background: ${err.message}`);
  process.exit(1);
});
