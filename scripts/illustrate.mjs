#!/usr/bin/env node
/**
 * CLI helper around illustration.mjs.
 *
 *   node scripts/illustrate.mjs prompt --role cover --subject "..." [--mood "..."]
 *   node scripts/illustrate.mjs process --in a.png --out b.png --mode ink --tint "#A82026"
 */
import path from 'node:path';
import { buildPrompt, processIllustration } from './lib/illustration.mjs';

function parseArgs(argv) {
  const opts = {};
  for (let i = 0; i < argv.length; i += 1) {
    const arg = argv[i];
    if (!arg.startsWith('--')) throw new Error(`unexpected argument: ${arg}`);
    const key = arg.slice(2);
    const next = () => {
      const v = argv[i + 1];
      if (v === undefined || v.startsWith('--')) throw new Error(`missing value for ${arg}`);
      i += 1;
      return v;
    };
    // boolean flags
    if (key === 'help') opts.help = true;
    else opts[key] = next();
  }
  return opts;
}

const HELP = `Usage:
  node scripts/illustrate.mjs prompt --role <cover|section|highlight|calligraphy> --subject "<what to draw>" [--mood "<mood>"] [--palette "<colour phrase or hex list>"]
  node scripts/illustrate.mjs process --in <png> --out <png> [--mode ink|key-white|duotone|ghost] [--tint "#A82026"] [--fade 0.12] [--max-size 1600] [--threshold 0.9]

The prompt subcommand prints the JSON arguments for the generate_image tool.
`;

async function main() {
  const [command, ...rest] = process.argv.slice(2);
  const opts = parseArgs(rest);
  if (!command || command === '--help' || opts.help) {
    process.stdout.write(HELP);
    return;
  }

  if (command === 'prompt') {
    const args = buildPrompt({
      role: opts.role || 'cover',
      subject: opts.subject,
      mood: opts.mood,
      palette: opts.palette,
    });
    process.stdout.write(`${JSON.stringify(args, null, 2)}\n`);
    return;
  }

  if (command === 'process') {
    const input = opts.in || opts.input;
    const output = opts.out || opts.output;
    if (!input || !output) throw new Error('process needs --in and --out');
    const result = await processIllustration({
      input: path.resolve(input),
      output: path.resolve(output),
      mode: opts.mode || 'ink',
      tint: opts.tint,
      fade: opts.fade === undefined ? undefined : Number(opts.fade),
      maxSize: opts['max-size'] === undefined ? undefined : Number(opts['max-size']),
      threshold: opts.threshold === undefined ? undefined : Number(opts.threshold),
    });
    process.stdout.write(`${result.output}\n`);
    return;
  }

  throw new Error(`unknown command "${command}" (prompt | process)`);
}

main().catch((err) => {
  console.error(`illustrate: ${err.message}`);
  process.exit(1);
});
