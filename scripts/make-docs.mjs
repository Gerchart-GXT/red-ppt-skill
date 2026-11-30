// Generate references/components.md from assets/components/manifest.json.
// Run after `node scripts/prepare-components.mjs` so the catalogue cannot drift
// from the actual library.
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const manifest = JSON.parse(fs.readFileSync(path.join(ROOT, 'assets/components/manifest.json'), 'utf8'));
const outFile = path.join(ROOT, 'references/components.md');

const ROLE_ZH = {
  heading: '标题',
  label: '标签',
  number: '数字',
  body: '正文',
  caption: '说明',
  unit: '单位',
};

const rows = manifest.components.map((c) => {
  const text = c.slots.filter((s) => s.type === 'text');
  const charts = c.slots.filter((s) => s.type === 'chart');
  return { c, text, charts };
});

const lines = [];
lines.push('# 组件库（35 个版式）');
lines.push('');
lines.push('由 `node scripts/make-docs.mjs` 从 `assets/components/manifest.json` 生成，请勿手改。');
lines.push('');
lines.push(`画布 1920x1080px（${manifest.canvas.width}x${manifest.canvas.height} EMU）；内容区 x ${manifest.contentBox.x}..${manifest.contentBox.x + manifest.contentBox.w}、y ${manifest.contentBox.y}..${manifest.contentBox.y + manifest.contentBox.h}（px）。标题由 ` + '`build.mjs` 在 y 90..180 处原生绘制，组件本身不含标题。');
lines.push('');
lines.push('## 速查表');
lines.push('');
lines.push('| id | 名称 | 结构 | 容量 | 槽位 |');
lines.push('|---|---|---|---|---|');
for (const { c, text, charts } of rows) {
  const slots = `${text.length} 文本${charts.length ? ` + ${charts.length} 图表` : ''}`;
  lines.push(`| \`${c.id}\` | ${c.name} | ${c.pattern} | ${c.capacity} | ${slots} |`);
}
lines.push('');
lines.push('## 逐个说明');
for (const { c, text, charts } of rows) {
  lines.push('');
  lines.push(`### ${c.name} — \`${c.id}\``);
  lines.push('');
  lines.push(`- 结构：${c.pattern}；容量：${c.capacity}`);
  lines.push(`- 适用：${(c.bestFor || []).join('、')}`);
  if (c.description) lines.push(`- 说明：${c.description}`);
  if (c.optional?.length) lines.push(`- 可留空：${c.optional.join('、')}`);
  lines.push(`- 预览：\`assets/components/${c.preview}\``);
  lines.push('');
  lines.push('| 槽位 | 类型 | 角色 | 上限 | 字号 | 分组 |');
  lines.push('|---|---|---|---|---|---|');
  for (const s of text) {
    lines.push(`| \`${s.key}\` | 文本 | ${ROLE_ZH[s.role] || s.role} | ${s.maxChars} 字 / ${s.maxLines} 行 | ${s.fontPt}pt | ${s.group || ''} |`);
  }
  for (const s of charts) {
    lines.push(`| \`${s.key}\` | 图表 | ${s.chartType} | ${s.categories} 类 × ${s.series} 系列 | — | ${s.group || ''} |`);
  }
}

fs.writeFileSync(outFile, `${lines.join('\n')}\n`);
console.log(`components.md: ${rows.length} components → ${path.relative(ROOT, outFile)}`);
