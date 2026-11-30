#!/usr/bin/env node
/**
 * Build the component library from the source layout deck.
 *
 *   node scripts/prepare-components.mjs
 *
 * Produces (all deterministic):
 *   assets/components/components.pptx        35 cleaned, content-agnostic slides
 *   assets/components/manifest.json          metadata + slot map for every slide
 *   assets/components/previews/cNN.png        1600x900 preview on the real background
 *   assets/components/previews/_sheet.png     numbered contact sheet
 *
 * See references/CONTRACT.md, section "Component library".
 */
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { unzipSync, zipSync } from 'fflate';
import sharp from 'sharp';
import * as K from '@office-kit/pptx';
import { loadPresentationFile, savePresentationToFile } from '@office-kit/pptx/node';
import { auditTextLayout } from '@office-kit/pptx-preview';
import { renderBackground } from './lib/background.mjs';
import { pptxToPngs } from './lib/render.mjs';
import { ASSETS_DIR, PALETTE, px2emu } from './lib/palette.mjs';
import {
  CANVAS, CONTENT_BOX, COMPONENT_PALETTE, EMU_PER_PX, MIN_FONT_PT, PX_PER_PT,
  allElements, clipToCrop, growShapeBox, collectSlots, colorMapOf, descendants, directChild, elementChildren,
  enforceFontFloor, fitToContentBox, genericText, inferRole, normalizeFonts, normalizeThemeFonts,
  parseXml, pxBox, removeSlideChrome, replaceTextWithPlaceholders, resolveColors,
  scaleShapeTypography, clampTextInsets, serializeXml, shapeText, snapColor, stripAutofit, themeColors,
  txBody, walkShapes, renameShape, sortReadingOrder,
} from './lib/components-prep.mjs';
import { COMPONENTS_DIR, COMPONENTS_MANIFEST, COMPONENTS_PPTX } from './lib/components.mjs';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const SOURCE_DECK = path.join(ASSETS_DIR, 'source', 'layout-library.pptx');
const PREVIEW_DIR = path.join(COMPONENTS_DIR, 'previews');
const WORK = path.join(ROOT, '.components-work');

/* -------------------------------------------------------------- metadata */

/**
 * One entry per source slide: english slug, Chinese name, diagram pattern,
 * neutral description, generic use cases and a capacity summary. Written after
 * inspecting every source rendering; no business domain wording survives.
 */
const META = [
  { slug: 'three-column-metrics', name: '三段指标概览', pattern: 'kpi-grid',
    description: '三栏并列的指标概览：每栏一个主题、一组数字指标与说明行，下方补充一张三段占比图。',
    bestFor: ['3 pillars of metrics', 'quarterly snapshot', 'three workstreams'], capacity: '3 columns x (title + 3 metrics + 2 lines) + summary row' },
  { slug: 'four-stage-roadmap', name: '四阶段路径规划', pattern: 'phased-process',
    description: '四个阶段自上而下的路径规划：每阶段一行编号、阶段名与说明，右侧标注目标值。',
    bestFor: ['4-phase plan', 'roadmap', 'stage goals'], capacity: '4 rows x (index + stage + 2 lines) + goal column' },
  { slug: 'wooden-barrel-two-column', name: '双栏短板分析', pattern: 'comparison',
    description: '左右双栏的对照页：左栏一组要点，右栏一组说明，底部两条结论条。',
    bestFor: ['pros and cons', 'current vs target', 'cause and fix'], capacity: '2 columns x (heading + 3 lines) + 2 conclusion bars' },
  { slug: 'two-column-strategy', name: '双栏策略分析', pattern: 'comparison',
    description: '双栏策略页：左侧纵向标签组，中间三张竖卡，右侧说明清单与底部标签行。',
    bestFor: ['strategy pillars', '3 options', 'initiative list'], capacity: '3 cards x (title + 2 lines) + tag row' },
  { slug: 'five-step-improvement', name: '五步问题改进', pattern: 'steps',
    description: '五张编号卡片横向排开，每张给出问题、措施与结果三段短句，右侧留一段总结。',
    bestFor: ['5 corrective actions', 'problem to result chain', 'checklist'], capacity: '5 cards x (index + 3 short lines)' },
  { slug: 'four-quadrant-focus', name: '四象限聚焦', pattern: 'matrix',
    description: '四张并列卡片围绕一个中心主题，每张卡片带图标、标题与两条要点。',
    bestFor: ['4 workstreams', 'four factors', 'matrix of actions'], capacity: '4 cards x (title + 2 lines)' },
  { slug: 'ribbon-process-four', name: '缎带四步流程', pattern: 'phased-process',
    description: '斜向缎带贯穿四个编号节点，节点下方配文字说明，左下角是流程提示。',
    bestFor: ['campaign flow', '4-step rollout', 'process with milestones'], capacity: '4 nodes x (title + 2 lines)' },
  { slug: 'challenge-cards', name: '挑战卡片组', pattern: 'cards',
    description: '顶部一行大标题，下面四张卡片围出中心圆，每张卡片标题加两行说明。',
    bestFor: ['4 challenges', 'risk map', 'capability gaps'], capacity: '4 cards x (title + 2 lines) + centre label' },
  { slug: 'decision-path-loop', name: '决策路径环', pattern: 'flow',
    description: '环形路径串联多个决策节点，底部一排行标签，中间一条横向说明带。',
    bestFor: ['decision flow', 'customer journey', 'loop with 4 gates'], capacity: '5 nodes x (title + 1 line) + 4 bottom tags' },
  { slug: 'industry-scale-dashboard', name: '行业规模看板', pattern: 'kpi-grid',
    description: '顶栏四个大号指标，中部三列图文块，底部一行五段标签。',
    bestFor: ['market sizing', 'KPI dashboard', '5 segments'], capacity: '4 KPI tiles + 3 blocks x 2 lines + 5 tags' },
  { slug: 'core-technology-rails', name: '核心技术三段图', pattern: 'hub-spoke',
    description: '中央三个相连的技术模块，四周放射出说明文字，顶部一句总述。',
    bestFor: ['technology stack', '3 core capabilities', 'hub and spokes'], capacity: '3 hub nodes + 6 surrounding notes' },
  { slug: 'five-year-timeline', name: '五年规划时间轴', pattern: 'timeline',
    description: '横向五段时间轴，每段一张卡片说明年度主题，底部一排要点条。',
    bestFor: ['5-year plan', 'milestone timeline', 'phased roadmap'], capacity: '5 phases x (title + 3 lines) + 5 detail bars' },
  { slug: 'five-step-cycle', name: '五步循环体系', pattern: 'cycle',
    description: '中心圆加五个环绕节点，节点之间用弧形箭头连接，圆外配说明短句。',
    bestFor: ['PDCA-style loop', '5-step cycle', 'continuous improvement'], capacity: '5 nodes x (title + 2 lines) + centre label' },
  { slug: 'five-step-ladder', name: '五阶递进阶梯', pattern: 'steps',
    description: '五个编号阶段自左向右逐级抬升，每级带标题与说明，右侧是一个圆角说明框。',
    bestFor: ['maturity levels', '5-stage progression', 'capability ladder'], capacity: '5 stages x (index + title + 2 lines)' },
  { slug: 'funnel-three-layer', name: '三阶漏斗', pattern: 'funnel',
    description: '左侧纵向标签列，中部三阶递进的大编号块，右侧指标卡与一组说明文字。',
    bestFor: ['funnel stages', '3-step conversion', 'campaign planning'], capacity: '3 funnel steps + 3 metric cards + side note' },
  { slug: 'process-flow-four', name: '四段流程图', pattern: 'phased-process',
    description: '上方一行四个阶段块（含图标与体量说明），下方一条折线把四个阶段串成流程。',
    bestFor: ['end-to-end process', '4 phases', 'product lifecycle'], capacity: '4 stage blocks + 4 flow labels' },
  { slug: 'improvement-plan-waterfall', name: '改进计划瀑布', pattern: 'waterfall',
    description: '左侧瀑布式递减的横幅，配百分比数字，右侧与底部是逐条改进措施的说明卡片。',
    bestFor: ['before/after split', 'reduction plan', 'cost breakdown'], capacity: '6 bars with values + 4 note cards' },
  { slug: 'half-year-review', name: '上下半期对照', pattern: 'comparison',
    description: '左右两个大弧形分区各放一组要点，中间竖线分隔，上下各一条总结。',
    bestFor: ['first half vs second half', 'two periods', 'review and plan'], capacity: '2 halves x (title + 3 bullets)' },
  { slug: 'planning-flow-three', name: '策划执行流程', pattern: 'flow',
    description: '居中三列编号区块，左右两侧各配一组说明箭头，右侧是流程清单。',
    bestFor: ['execution flow', '3-stage plan', 'project pipeline'], capacity: '3 numbered blocks + 4 side notes' },
  { slug: 'loop-operation-diagram', name: '运营循环图', pattern: 'cycle',
    description: '中央环形结构，四个象限各放一个节点与说明，外圈四角补充备注。',
    bestFor: ['operating rhythm', '4-stage loop', 'monthly cadence'], capacity: '4 elements x (title + 2 lines)' },
  { slug: 'pdca-cycle', name: 'PDCA 四段环', pattern: 'cycle',
    description: '四段环形箭头围出中心标题，四个角各挂一张说明卡，右下角是校对提示。',
    bestFor: ['PDCA loop', '4-phase control', 'audit cycle'], capacity: '4 ring segments + 4 corner cards' },
  { slug: 'activity-workflow', name: '活动策划工作流', pattern: 'process',
    description: '上下两条泳道：上方四格策划步骤，下方四格执行步骤，左侧纵向标签区分阶段。',
    bestFor: ['two-lane workflow', 'plan and execute', 'swimlane process'], capacity: '2 lanes x 4 cells x (title + 2 lines)' },
  { slug: 'five-stage-ascent', name: '五阶跃升路径', pattern: 'steps',
    description: '五张倾斜卡片自左向右抬升，每张给出阶段名、两句说明与一个百分比。',
    bestFor: ['5 maturity stages', 'progression with KPIs', 'migration path'], capacity: '5 cards x (title + 2 lines + value)' },
  { slug: 'dual-engine-split', name: '双引擎对照', pattern: 'comparison',
    description: '左右两块半圆，各放一组要点清单，中间是三行对照标签，右侧是结论条。',
    bestFor: ['two engines', 'upgrade vs transformation', 'two strategies'], capacity: '2 halves x (title + 3 items) + 3 tags' },
  { slug: 'workflow-vector', name: '工作流程向量图', pattern: 'flow',
    description: '中央菱形节点向四周发散四个方向，每个方向带一条说明，底部一行阶段条。',
    bestFor: ['workflow overview', 'central stage with 4 outputs', 'delivery flow'], capacity: 'centre + 4 branches x (title + 1 line)' },
  { slug: 'escalating-arrow-steps', name: '递进箭头流程', pattern: 'steps',
    description: '底部一条大箭头按三段切分，每段上方叠一张说明卡，强调方向与顺序。',
    bestFor: ['3-step sequence', 'direction of travel', 'stage emphasis'], capacity: '3 segments x (title + 2 lines)' },
  { slug: 'data-dashboard', name: '图表看板', pattern: 'dashboard',
    description: '左上四宫格说明块，右上五个小图表，下方三个图例卡与两张环形图。',
    bestFor: ['dashboard of charts', 'multi-chart summary', 'metrics overview'], capacity: '5 charts + 2 doughnuts + 3 caption cards' },
  { slug: 'data-two-column', name: '双栏数据展示', pattern: 'kpi-grid',
    description: '左右两栏：左栏一列大号数字，右栏一列指标说明，顶部有小标签。',
    bestFor: ['metric vs explanation', 'two-column KPI', 'scorecard'], capacity: '2 columns x (label + value + note)' },
  { slug: 'iceberg-model', name: '冰山模型', pattern: 'layered-model',
    description: '右侧一座冰山图形，分显性与隐性两层，左右两侧各挂说明卡与占比数字。',
    bestFor: ['visible vs hidden factors', 'two-layer model', 'root causes'], capacity: '2 layers + 3 side cards' },
  { slug: 'chart-panel-four', name: '四栏图表页', pattern: 'dashboard',
    description: '四列卡片，每列顶部一个类目标题，中部一个柱图，底部一行指标与一句结论。',
    bestFor: ['4 categories with charts', 'comparison dashboard', 'panel of columns'], capacity: '4 panels x (label + chart + target + 1 line)' },
  { slug: 'quadrant-bubbles', name: '四象限气泡图', pattern: 'matrix',
    description: '四象限分区，每个象限散布若干带说明的气泡点，中央竖条做分隔。',
    bestFor: ['quadrant map', 'scatter of topics', '2x2 analysis'], capacity: '4 quadrants x 6 bubble labels' },
  { slug: 'fishbone-diagram', name: '鱼骨分析图', pattern: 'fishbone',
    description: '一条主骨指向右侧结论，上下四根支骨各带编号与两条要点。',
    bestFor: ['root cause analysis', 'cause and effect', 'issues breakdown'], capacity: '4 branches x (title + 2 lines)' },
  { slug: 'six-gap-list', name: '六项差距清单', pattern: 'cards',
    description: '六个编号卡片围绕中心结论排开，每张卡片一句问题、一句改进。',
    bestFor: ['6 gaps', 'finding and fix pairs', 'audit findings'], capacity: '6 cards x (index + 2 lines)' },
  { slug: 'gantt-schedule', name: '甘特排期', pattern: 'gantt',
    description: '左侧一行阶段、一行月份的表格骨架，右侧用色块条表示每项任务的起止与完成度。',
    bestFor: ['project schedule', 'month-by-month plan', 'timeline with progress'], capacity: '7 task rows x 12 months' },
  { slug: 'pyramid-five-level', name: '五层金字塔', pattern: 'pyramid',
    description: '五层金字塔自下而上收窄，每层左右各带说明文字，顶部一个结论标签。',
    bestFor: ['5-level hierarchy', 'priority stack', 'foundation to apex'], capacity: '5 layers x (label + 1 side note)' },
];

/* ------------------------------------------------------------ small tools */

const decoder = new TextDecoder();
const encoder = new TextEncoder();
const readText = (zip, name) => decoder.decode(zip[name]);
const slug = (s) => s.replace(/[^a-z0-9]+/gi, '-').replace(/^-|-$/g, '').toLowerCase();

function parseRels(xml) {
  const out = {};
  if (!xml) return out;
  for (const m of xml.matchAll(/<Relationship\b[^>]*>/g)) {
    const tag = m[0];
    const id = /Id="([^"]+)"/.exec(tag)?.[1];
    const target = /Target="([^"]+)"/.exec(tag)?.[1];
    const type = /Type="([^"]+)"/.exec(tag)?.[1] || '';
    if (id && target) out[id] = { target: target.replace(/^\//, ''), type };
  }
  return out;
}

function slidePathOf(base, relTarget) {
  const dir = path.posix.dirname(base);
  return path.posix.normalize(path.posix.join(dir, relTarget));
}

const CHART_RAMP = [
  COMPONENT_PALETTE.red500,
  COMPONENT_PALETTE.navy,
  COMPONENT_PALETTE.redTint1,
  COMPONENT_PALETTE.navyPale,
  COMPONENT_PALETTE.gold,
  COMPONENT_PALETTE.grey400,
];

const CN_NUM = ['一', '二', '三', '四', '五', '六', '七', '八', '九', '十', '十一', '十二'];

/* ------------------------------------------------------------ slide build */

function themeForMaster(zip, masterPart) {
  const rels = parseRels(readText(zip, masterPart.replace('slideMasters/', 'slideMasters/_rels/') + '.rels'));
  const themeRel = Object.values(rels).find((r) => /theme$/.test(r.type));
  const themePart = themeRel ? slidePathOf(masterPart, themeRel.target) : 'ppt/theme/theme1.xml';
  const themeXml = readText(zip, themePart);
  return { themePart, colors: themeColors(themeXml), xml: themeXml };
}

/** Replace a table's cell text with neutral placeholders. */
function neutraliseTable(frame) {
  for (const cell of descendants(frame, 'a:tc')) {
    for (const p of descendants(cell, 'a:p')) {
      const runs = elementChildren(p).filter((c) => c.nodeName === 'a:r');
      if (!runs.length) continue;
      for (const extra of runs.slice(1)) p.removeChild(extra);
      const t = directChild(runs[0], 'a:t');
      const original = t ? t.textContent : '';
      if (!t || !original.trim()) continue;
      t.textContent = genericText(original, { maxEm: 8 });
    }
  }
}

function buildSlide(zip, slidePart, ctx) {
  const doc = parseXml(readText(zip, slidePart));
  const removedChrome = removeSlideChrome(doc);
  stripAutofit(doc);
  normalizeFonts(doc);
  const colorsChanged = resolveColors(doc, { theme: ctx.colors, clrMap: ctx.clrMap });
  const clip = clipToCrop(doc);
  const fit = fitToContentBox(doc);
  if (!fit) return { skipped: true };
  scaleShapeTypography(doc, fit.k);
  clampTextInsets(doc);

  // Floor every text-bearing shape to the minimum readable size (in its own
  // coordinate space, so group children use their group's scale).
  let floored = 0;
  for (const rec of walkShapes(doc)) {
    if (rec.tag !== 'p:sp' || !rec.abs) continue;
    if (!shapeText(rec.node).trim()) continue;
    floored += enforceFontFloor(rec.node, rec.scale.x);
  }

  const provisional = collectSlots(doc);
  for (const slot of provisional.slots) {
    const plan = ctx.plan.get(slot.key);
    if (plan && plan.grow) growShapeBox(slot.rec, plan.grow.x, plan.grow.y);
  }
  // Guarantee one glyph / one line fits: a text box that is narrower than a
  // single character (or shorter than its line box) is grown symmetrically —
  // the text stays centred, so the look is unchanged while the stored box
  // matches what the label really needs (never beyond the safe area).
  for (const slot of provisional.slots) {
    const cap = slot.cap;
    const needW = cap.fontPt * PX_PER_PT * 1.05;
    const needH = cap.fontPt * PX_PER_PT * 1.45;
    const dx = Math.max(0, needW - cap.usableW);
    const dy = Math.max(0, needH - cap.usableH);
    if (dx > 0.5 || dy > 0.5) growShapeBox(slot.rec, dx, dy + 1);
  }
  const first = collectSlots(doc);
  for (const slot of first.slots) {
    const cap = slot.cap;
    const plan = ctx.plan.get(slot.key);
    const shrink = plan?.shrink ?? 1;
    replaceTextWithPlaceholders(doc, slot.rec.node, {
      maxEm: cap.maxEm * shrink,
      charsPerLine: cap.charsPerLine,
      maxLines: cap.maxLines,
      seed: slot.key.charCodeAt(1) + slot.key.charCodeAt(2),
    });
    renameShape(slot.rec.node, `slot:${slot.key}`);
  }
  for (const chart of first.charts) renameShape(chart.rec.node, `slot:${chart.key}`);

  for (const frame of descendants(doc.documentElement, 'p:graphicFrame')) {
    if (descendants(frame, 'a:tbl').length) neutraliseTable(frame);
  }

  return { xml: serializeXml(doc), stats: { k: fit.k, floored, colorsChanged, clip, removedChrome } };
}

/** Strip a master / layout down to a bare theme carrier. */
function neutraliseMasterPart(xml, { keepTxStyles = true } = {}) {
  const doc = parseXml(xml);
  const cSld = doc.getElementsByTagName('p:cSld')[0];
  if (cSld) {
    for (const child of [...elementChildren(cSld)]) {
      if (child.nodeName === 'p:bg') cSld.removeChild(child);
      if (child.nodeName === 'p:spTree') {
        for (const shape of [...elementChildren(child)]) {
          if (/^p:(sp|pic|grpSp|graphicFrame|cxnSp|contentPart)$/.test(shape.nodeName)) child.removeChild(shape);
        }
      }
    }
  }
  for (const node of [...descendants(doc.documentElement, 'p:hf')]) {
    if (!keepTxStyles) node.parentNode.removeChild(node);
  }
  // keep the background fill transparent: an explicit background would paint over the
  // build's own plate
  return serializeXml(doc);
}

/* ------------------------------------------------------------ package step */

function assemblePackage(zip, transformed, ctx) {
  const out = { ...zip };
  for (const [part, xml] of transformed) out[part] = encoder.encode(xml);

  // single neutral master, only the layouts the slides actually use
  const presXml = readText(zip, 'ppt/presentation.xml');
  const presRels = parseRels(readText(zip, 'ppt/_rels/presentation.xml.rels'));
  const masterRels = Object.entries(presRels).filter(([, r]) => /slideMaster$/.test(r.type));
  const keepMasterPart = ctx.masterPart;
  const keepMasterRel = masterRels.find(([, r]) => slidePathOf('ppt/presentation.xml', r.target) === keepMasterPart);
  let newPres = presXml;
  for (const [rid, rel] of masterRels) {
    const part = slidePathOf('ppt/presentation.xml', rel.target);
    if (part !== keepMasterPart) {
      newPres = newPres.replace(new RegExp(`<p:sldMasterId\\b[^>]*r:id="${rid}"\\s*/>`), '');
      delete out['ppt/_rels/presentation.xml.rels'];
      ctx.presRelsDrop.add(rid);
    }
  }
  if (keepMasterRel) {
    const targetLayouts = new Set(ctx.usedLayouts);
    const masterRelsPath = keepMasterPart.replace('slideMasters/', 'slideMasters/_rels/') + '.rels';
    const masterRelsXml = readText(zip, masterRelsPath);
    const layoutRels = parseRels(masterRelsXml);
    let newMasterRels = masterRelsXml;
    for (const [rid, rel] of Object.entries(layoutRels)) {
      const part = slidePathOf(keepMasterPart, rel.target);
      if (/slideLayouts\//.test(part) && !targetLayouts.has(part)) {
        newMasterRels = newMasterRels.replace(new RegExp(`<Relationship\\b[^>]*Id="${rid}"[^>]*/>`), '');
        ctx.masterLayoutsDrop.add(rid);
      }
    }
    out[masterRelsPath] = encoder.encode(newMasterRels);
    const masterXml = readText(zip, keepMasterPart);
    let newMaster = masterXml;
    const layoutIdLst = /<p:sldLayoutIdLst>[\s\S]*?<\/p:sldLayoutIdLst>/.exec(newMaster);
    if (layoutIdLst) {
      let block = layoutIdLst[0];
      for (const rid of ctx.masterLayoutsDrop) {
        block = block.replace(new RegExp(`<p:sldLayoutId\\b[^>]*r:id="${rid}"\\s*/>`), '');
      }
      newMaster = newMaster.replace(layoutIdLst[0], block);
    }
    out[keepMasterPart] = encoder.encode(neutraliseMasterPart(newMaster));
  }
  out['ppt/presentation.xml'] = encoder.encode(newPres);

  // neutral used layouts
  for (const part of ctx.usedLayouts) {
    if (out[part]) out[part] = encoder.encode(neutraliseMasterPart(readText(zip, part)));
  }

  // theme fonts
  for (const part of Object.keys(out)) {
    if (/^ppt\/theme\/theme\d+\.xml$/.test(part)) {
      out[part] = encoder.encode(normalizeThemeFonts(readText(out, part)));
    }
  }

  // drop notes, tags, thumbnails: they carry copy that is not part of a component
  for (const part of Object.keys(out)) {
    if (/^ppt\/(notesSlides|notesMasters|handoutMasters|tags)\//.test(part)) delete out[part];
  }
  if (out['docProps/thumbnail.jpeg']) delete out['docProps/thumbnail.jpeg'];
  if (out['_rels/.rels']) {
    out['_rels/.rels'] = encoder.encode(readText(out, '_rels/.rels')
      .replace(/<Relationship\b[^>]*Target="docProps\/thumbnail\.jpeg"[^>]*\/>/, ''));
  }
  // strip notes/tag relationships from slides
  for (const part of Object.keys(out)) {
    if (!/^ppt\/slides\/_rels\/.*\.rels$/.test(part)) continue;
    let xml = readText(out, part);
    xml = xml.replace(/<Relationship\b[^>]*(notesSlide|tags)[^>]*\/>/g, '');
    out[part] = encoder.encode(xml);
  }
  // core properties: neutral, deterministic
  if (out['docProps/core.xml']) {
    out['docProps/core.xml'] = encoder.encode(
      readText(out, 'docProps/core.xml')
        .replace(/<dc:title>[\s\S]*?<\/dc:title>/, '<dc:title>Component library</dc:title>')
        .replace(/<dc:creator>[\s\S]*?<\/dc:creator>/, '<dc:creator>red-ppt-skill</dc:creator>')
        .replace(/<cp:lastModifiedBy>[\s\S]*?<\/cp:lastModifiedBy>/, '<cp:lastModifiedBy>red-ppt-skill</cp:lastModifiedBy>'),
    );
  }
  recordPresRels(out, zip, ctx);
  return out;
}

function recordPresRels(out, sourceZip, ctx) {
  const relsPath = 'ppt/_rels/presentation.xml.rels';
  if (!ctx.presRelsDrop.size) return;
  let xml = readText(sourceZip, relsPath);
  for (const rid of ctx.presRelsDrop) {
    xml = xml.replace(new RegExp(`<Relationship\\b[^>]*Id="${rid}"[^>]*/>`), '');
  }
  out[relsPath] = encoder.encode(xml);
}

function writeZip(parts) {
  const files = {};
  for (const [name, data] of Object.entries(parts)) {
    files[name] = [data, { mtime: new Date('2020-01-01T00:00:00Z'), level: 6 }];
  }
  return zipSync(files, { level: 6 });
}

/** Drop [Content_Types].xml overrides that point at removed parts. */
function pruneContentTypes(parts) {
  const xml = readText(parts, '[Content_Types].xml');
  const names = new Set(Object.keys(parts));
  const cleaned = xml.replace(/<Override\b[^>]*PartName="([^"]+)"[^>]*\/>/g, (match, partName) => {
    const p = partName.replace(/^\//, '');
    return names.has(p) ? match : '';
  });
  parts['[Content_Types].xml'] = encoder.encode(cleaned);
}

/* ---------------------------------------------------------- chart rewrite */

function normalizeTextStyles(node) {
  if (!node || typeof node !== 'object') return;
  if (Array.isArray(node)) {
    for (const item of node) normalizeTextStyles(item);
    return;
  }
  for (const [key, value] of Object.entries(node)) {
    if (key === 'sizePt' && typeof value === 'number' && value < MIN_FONT_PT) node[key] = MIN_FONT_PT;
    else if ((key === 'font' || key === 'fontComplexScript') && typeof value === 'string') node[key] = 'Microsoft YaHei';
    else normalizeTextStyles(value);
  }
}

function genericChartSpec(spec) {
  const count = spec.categories.length;
  const categories = Array.from({ length: count }, (_, i) => `类别${CN_NUM[i] || i + 1}`);
  const series = spec.series.map((s, i) => {
    const next = { ...s, name: `系列${CN_NUM[i] || i + 1}` };
    if (s.color === undefined) next.color = CHART_RAMP[i % CHART_RAMP.length];
    if (['pie', 'doughnut'].includes(spec.kind)) {
      next.pointColors = Array.from({ length: count }, (_, p) => CHART_RAMP[(p + i) % CHART_RAMP.length]);
      next.lineColor = COMPONENT_PALETTE.white;
    } else if (spec.kind === 'line' || spec.kind === 'area') {
      next.lineColor = next.color;
      next.markerColor = next.color;
    }
    return next;
  });
  const next = { ...spec, categories, series };
  normalizeTextStyles(next);
  return next;
}

async function applyCharts(pres, stats) {
  const slides = K.getSlides(pres);
  for (const [index, slide] of slides.entries()) {
    for (const chart of K.getSlideCharts(slide)) {
      const spec = K.getShapeChartSpec(chart.shape);
      if (!spec) continue;
      const generic = genericChartSpec(spec);
      if (!K.isChartSpec(generic)) {
        stats.warnings.push(`chart ${index + 1}/${K.getShapeName(chart.shape)}: spec not writable, skipped`);
        continue;
      }
      try {
        K.setChartSpec(chart, generic);
        stats.charts += 1;
      } catch (error) {
        stats.warnings.push(`chart ${index + 1}: ${error.message}`);
      }
    }
  }
}

/* ------------------------------------------------------------- curation */

/**
 * Per-slide repairs for source layouts whose geometry cannot be fitted
 * generically. Applied once, after the charts are neutralised and before the
 * package is validated; the manifest is built afterwards, so the result is
 * what authors see.
 *
 * `quadrant-bubbles` (source slide 31): the two category panels are custom paths
 * whose visible ink is a thin sliver of a very wide bounding box — after
 * fitting, the white vertical labels end up on bare paper. Replace the panels
 * with plain rounded rectangles inside the content box and recentre the
 * labels on them.
 */
const CURATED = {
  'quadrant-bubbles': repairQuadrantMap,
};

function repairQuadrantMap(slide, stats) {
  const EMU = 6350;
  const shapes = K.getSlideShapes(slide);
  const box = (shape) => K.getShapeBounds(shape);
  const sizeOf = (shape) => {
    const b = box(shape);
    return b ? { w: b.w / EMU, h: b.h / EMU } : null;
  };

  // Two category panels whose ink is a sliver of a mostly off-canvas path, plus
  // the four white vertical labels that sat on them. The panels cannot be
  // rebuilt faithfully inside the content box, so drop the whole side band: the
  // bubble matrix reads on its own and the page title carries the framing.
  const doomed = shapes.filter((s) => {
    const size = sizeOf(s);
    if (!size) return false;
    const tallPanel = size.w > 200 && size.w < 320 && size.h > 600;
    const verticalLabel = size.w > 180 && size.h > 40 && size.h < 110;
    return tallPanel || verticalLabel;
  });
  if (!doomed.length) {
    stats.warnings.push('quadrant-bubbles: no side band found; left as is');
    return;
  }
  for (const shape of doomed) K.removeShape(shape);

  // The bubbles were drawn for a white panel; on paper their 10 % tint and pale
  // labels nearly vanish, so give them a readable tint and ink.
  let tinted = 0;
  for (const shape of K.getSlideShapes(slide)) {
    if (K.getShapeKind(shape) !== 'shape') continue;
    const preset = K.getShapePreset?.(shape);
    const size = sizeOf(shape);
    if (!size || preset !== 'ellipse' || size.w > 130) continue;
    K.setShapeFill(shape, { color: PALETTE.red500, opacity: 0.16 });
    const text = (() => {
      try {
        return K.getShapeText(shape);
      } catch {
        return '';
      }
    })();
    if (text.trim()) K.setShapeTextFormat(shape, { color: '#6E1013' });
    tinted += 1;
  }
  stats.warnings.push(`quadrant-bubbles: removed ${doomed.length} off-canvas side-band shapes, tinted ${tinted} bubbles`);
}

/* ------------------------------------------------------------- audit loop */

function auditOverflow(pres) {
  const issues = auditTextLayout(pres, { tolerancePx: 2.5 });
  const byShape = new Map();
  for (const issue of issues) {
    if (issue.kind !== 'overflow-x' && issue.kind !== 'overflow-y') continue;
    if (!issue.shapeName || !issue.shapeName.startsWith('slot:')) continue;
    const key = `${issue.slideIndex}|${issue.shapeName}`;
    const prev = byShape.get(key);
    const amount = Math.max(issue.overflowPx, issue.shapeOverflowPx || 0);
    if (amount <= 2.5) continue;
    if (!prev || amount > prev.amount) byShape.set(key, { slideIndex: issue.slideIndex, name: issue.shapeName, kind: issue.kind, amount });
  }
  return [...byShape.values()];
}

/* ------------------------------------------------------------- build loop */

function prepare(zip, order, ctx, shrink) {
  const transformed = new Map();
  const slideStats = [];
  for (const [index, slidePart] of order.entries()) {
    const plan = new Map();
    for (const [key, value] of shrink) {
      const sep = key.indexOf('|');
      if (Number(key.slice(0, sep)) !== index) continue;
      plan.set(key.slice(sep + 1).replace(/^slot:/, ''), value);
    }
    const res = buildSlide(zip, slidePart, { ...ctx, plan });
    transformed.set(slidePart, res.xml);
    slideStats.push(res.stats);
  }
  return { transformed, slideStats };
}

async function main() {
  const started = Date.now();
  console.log(`[components] source ${path.relative(ROOT, SOURCE_DECK)}`);
  const srcBuffer = fs.readFileSync(SOURCE_DECK);
  const zip = unzipSync(new Uint8Array(srcBuffer));

  const presXml = readText(zip, 'ppt/presentation.xml');
  const presRels = parseRels(readText(zip, 'ppt/_rels/presentation.xml.rels'));
  const order = [...presXml.matchAll(/<p:sldId\b[^>]*r:id="([^"]+)"/g)]
    .map((m) => slidePathOf('ppt/presentation.xml', presRels[m[1]].target));

  const masterRels = Object.entries(presRels).filter(([, r]) => /slideMaster$/.test(r.type));
  const masterParts = masterRels.map(([, r]) => slidePathOf('ppt/presentation.xml', r.target));
  // master used by every slide: read the slide's own layout → master chain
  const usedLayouts = new Set();
  const usedMasters = new Set();
  for (const part of order) {
    const rels = parseRels(readText(zip, part.replace('slides/', 'slides/_rels/') + '.rels'));
    const layoutRel = Object.values(rels).find((r) => /slideLayout$/.test(r.type));
    if (!layoutRel) continue;
    const layoutPart = slidePathOf(part, layoutRel.target);
    usedLayouts.add(layoutPart);
    const layoutRels = parseRels(readText(zip, layoutPart.replace('slideLayouts/', 'slideLayouts/_rels/') + '.rels'));
    const masterRel = Object.values(layoutRels).find((r) => /slideMaster$/.test(r.type));
    if (masterRel) usedMasters.add(slidePathOf(layoutPart, masterRel.target));
  }
  const masterPart = [...usedMasters][0] || masterParts[masterParts.length - 1];
  const themeInfo = themeForMaster(zip, masterPart);
  const masterXml = readText(zip, masterPart);
  const clrMap = colorMapOf(masterXml);

  const ctx = {
    masterPart,
    usedLayouts: [...usedLayouts],
    colors: themeInfo.colors,
    clrMap,
    presRelsDrop: new Set(),
    masterLayoutsDrop: new Set(),
  };

  fs.mkdirSync(WORK, { recursive: true });
  fs.mkdirSync(COMPONENTS_DIR, { recursive: true });

  // text fitting: each pass shortens the placeholder text of overflowing slots
  const shrink = new Map();
  let lastReport = null;
  for (let pass = 1; pass <= 7; pass += 1) {
    const { transformed } = prepare(zip, order, ctx, shrink);
    const parts = assemblePackage(zip, transformed, ctx);
    pruneContentTypes(parts);
    const tmp = path.join(WORK, `pass-${pass}.pptx`);
    fs.writeFileSync(tmp, writeZip(parts));
    const pres = await loadPresentationFile(tmp);
    const stats = { charts: 0, warnings: [] };
    await applyCharts(pres, stats);
    const overflow = auditOverflow(pres);
    lastReport = { overflow, stats, pass };
    if (process.env.COMP_DEBUG) console.log('[debug] sample issues', JSON.stringify(overflow.slice(0, 12)));
    console.log(`[components] pass ${pass}: charts=${stats.charts} overflow=${overflow.length} size=${(fs.statSync(tmp).size / 1024).toFixed(0)}KB`);
    if (!overflow.length) break;
    let changed = false;
    for (const item of overflow) {
      const key = `${item.slideIndex}|${item.name}`;
      const entry = shrink.get(key) ?? { shrink: 1, grow: { x: 0, y: 0 } };
      if (entry.shrink > 0.4) {
        entry.shrink *= 0.7;
        changed = true;
      } else {
        // text is already minimal: widen the (invisible) box instead. Warped /
        // vertical text is measured approximately, so grow generously and on
        // both axes, capped so a label cannot swallow its neighbours.
        const step = Math.min(120, Math.max(12, item.amount * 3));
        if (item.kind === 'overflow-y') {
          entry.grow.y = Math.min(120, entry.grow.y + step);
          entry.grow.x = Math.min(120, entry.grow.x + 6);
        } else {
          entry.grow.x = Math.min(120, entry.grow.x + step);
          entry.grow.y = Math.min(120, entry.grow.y + 6);
        }
        changed = true;
      }
      shrink.set(key, entry);
    }
    if (!changed) break;
  }

  // final build with the settled shrink plan, charts applied, chart/tables fixed,
  // deck compacted and validated
  const { transformed } = prepare(zip, order, ctx, shrink);
  const parts = assemblePackage(zip, transformed, ctx);
  pruneContentTypes(parts);
  const finalTmp = path.join(WORK, 'final.pptx');
  fs.writeFileSync(finalTmp, writeZip(parts));
  const pres = await loadPresentationFile(finalTmp);
  const stats = { charts: 0, warnings: [] };
  await applyCharts(pres, stats);

  // curated per-slide repairs (geometry the generic fit cannot express)
  for (const [index, slide] of K.getSlides(pres).entries()) {
    const repair = CURATED[META[index]?.slug];
    if (repair) repair(slide, stats);
  }

  // one bare master + one bare layout, nothing else referenced
  for (const layout of K.getUnusedSlideLayouts(pres)) {
    try {
      K.removeSlideLayout(layout);
    } catch (error) {
      stats.warnings.push(`layout not removed: ${error.message}`);
    }
  }
  for (const master of K.getUnusedSlideMasters(pres)) {
    try {
      K.removeSlideMaster(pres, master.partName ?? master.name);
    } catch (error) {
      stats.warnings.push(`master not removed: ${error.message}`);
    }
  }
  K.compactPackage(pres);

  const problems = K.validatePresentation(pres);
  if (problems.length) {
    for (const p of problems.slice(0, 20)) console.error('[components] validate:', JSON.stringify(p).slice(0, 300));
    throw new Error(`validatePresentation returned ${problems.length} issue(s)`);
  }
  await savePresentationToFile(pres, COMPONENTS_PPTX);
  const finalOverflow = auditOverflow(await loadPresentationFile(COMPONENTS_PPTX));

  // final byte-level sanitation: resolve any scheme colour that survived the
  // chart writer, prune stale content types
  const finalZip = unzipSync(new Uint8Array(fs.readFileSync(COMPONENTS_PPTX)));
  const sanitized = sanitizePackage(finalZip, themeInfo, clrMap);
  fs.writeFileSync(COMPONENTS_PPTX, writeZip(sanitized));

  const reloaded = await loadPresentationFile(COMPONENTS_PPTX);
  const problems2 = K.validatePresentation(reloaded);
  if (problems2.length) throw new Error(`post-sanitise validation failed: ${problems2.length}`);

  const manifest = buildManifest(reloaded);
  fs.writeFileSync(COMPONENTS_MANIFEST, `${JSON.stringify(manifest, null, 2)}\n`);

  const report = {
    slides: K.getSlideCount(reloaded),
    sizeKb: Math.round(fs.statSync(COMPONENTS_PPTX).size / 1024),
    sourceKb: Math.round(srcBuffer.length / 1024),
    overflow: finalOverflow.length,
    charts: stats.charts,
    warnings: stats.warnings,
    ms: Date.now() - started,
  };
  console.log('[components]', JSON.stringify(report));
  if (finalOverflow.length) console.log('[components] residual overflow:', JSON.stringify(finalOverflow.slice(0, 10)));

  await renderPreviews(reloaded, manifest);

  // the intermediate decks are scratch: keep the skill directory clean
  fs.rmSync(WORK, { recursive: true, force: true });
  console.log(`[components] done in ${((Date.now() - started) / 1000).toFixed(1)}s`);
}

/* ------------------------------------------------------------- sanitising */

function sanitizePackage(zip, themeInfo, clrMap) {
  const out = { ...zip };
  for (const part of Object.keys(out)) {
    if (!/^ppt\/(slides|slideLayouts|slideMasters|charts)\//.test(part)) continue;
    if (!part.endsWith('.xml')) continue;
    let xml = readText(out, part);
    if (/schemeClr|prstClr|sysClr/.test(xml)) {
      const doc = parseXml(xml);
      resolveColors(doc, { theme: themeInfo.colors, clrMap });
      xml = serializeXml(doc);
    }
    if (/typeface="(?!Microsoft YaHei)/.test(xml)) {
      const doc = parseXml(xml);
      normalizeFonts(doc);
      xml = serializeXml(doc);
    }
    out[part] = encoder.encode(xml);
  }
  pruneContentTypes(out);
  return out;
}

/* --------------------------------------------------------------- manifest */

function buildManifest(pres) {
  const slides = K.getSlides(pres);
  const components = [];
  for (const [index, slide] of slides.entries()) {
    const doc = parseXml(K.getSlideXmlString(slide));
    const meta = META[index];
    const id = `c${String(index + 1).padStart(2, '0')}-${slug(meta.slug)}`;
    const analysis = collectSlots(doc);
    const chartSpecs = new Map(K.getSlideCharts(slide).map((c) => [K.getShapeName(c.shape), K.getShapeChartSpec(c.shape)]));

    const slots = [];
    const optional = [];
    for (const slot of analysis.slots) {
      const name = slot.rec.name;
      const key = name.startsWith('slot:') ? name.slice(5) : slot.key;
      const text = shapeText(slot.rec.node);
      const box = pxBox(slot.rec.abs);
      const cap = slot.cap;
      const record = {
        key,
        type: 'text',
        role: inferRole({ sample: text, fontPt: cap.fontPt, maxLines: cap.maxLines }),
        sample: text,
        maxChars: cap.maxChars,
        maxLines: cap.maxLines,
        box: {
          x: Math.round(box.x), y: Math.round(box.y), w: Math.round(box.w), h: Math.round(box.h),
        },
        fontPt: Math.round(cap.fontPt * 10) / 10,
      };
      if (slot.group) record.group = slot.group;
      slots.push(record);
      if (!text.trim()) optional.push(key);
    }
    for (const chart of analysis.charts) {
      const name = chart.rec.name;
      const key = name.startsWith('slot:') ? name.slice(5) : chart.key;
      const spec = chartSpecs.get(name);
      if (!spec) continue;
      slots.push({
        key,
        type: 'chart',
        chartType: spec.kind,
        categories: spec.categories.length,
        series: spec.series.length,
        sample: {
          categories: [...spec.categories],
          series: spec.series.map((s) => ({ name: s.name, values: [...s.values] })),
        },
      });
    }
    components.push({
      id,
      name: meta.name,
      sourceIndex: index + 1,
      pattern: meta.pattern,
      description: meta.description,
      bestFor: meta.bestFor,
      capacity: meta.capacity,
      preview: `previews/c${String(index + 1).padStart(2, '0')}.png`,
      slots,
      optional,
    });
  }
  return {
    version: 1,
    canvas: { width: CANVAS.w, height: CANVAS.h, unit: 'emu' },
    contentBox: { x: CONTENT_BOX.x, y: CONTENT_BOX.y, w: CONTENT_BOX.w, h: CONTENT_BOX.h, unit: 'px' },
    components,
  };
}


/* --------------------------------------------------------------- previews */

async function renderPreviews(pres, manifest) {
  fs.mkdirSync(PREVIEW_DIR, { recursive: true });
  const plate = path.join(WORK, 'plate.png');
  await renderBackground({ preset: 'balanced' }, plate, { width: 1600 });
  const plateBytes = new Uint8Array(fs.readFileSync(plate));

  const previewDeck = path.join(WORK, 'preview.pptx');
  const previewPres = await loadPresentationFile(COMPONENTS_PPTX);
  const slides = K.getSlides(previewPres);
  const titleY = px2emu(90);
  for (const [index, slide] of slides.entries()) {
    K.setSlideBackgroundImage(slide, plateBytes, { format: 'png' });
    const box = K.addSlideTextBox(slide, {
      x: px2emu(CONTENT_BOX.x),
      y: titleY,
      w: px2emu(1200),
      h: px2emu(90),
      text: '示例标题',
      name: 'preview-title',
    });
    K.setShapeRunFormat(box, 0, 0, { size: 27, bold: true, color: PALETTE.navy, font: 'Microsoft YaHei', fontEastAsian: 'Microsoft YaHei' });
    K.setShapeTextAnchor(box, 'center');
    K.setShapeTextWrap(box, 'none');
    void index;
  }
  await savePresentationToFile(previewPres, previewDeck);
  const pngs = await pptxToPngs(previewDeck, path.join(WORK, 'previews-raw'), { scale: 1.0 });

  const out = [];
  for (const [index, file] of pngs.entries()) {
    const target = path.join(PREVIEW_DIR, `c${String(index + 1).padStart(2, '0')}.png`);
    await sharp(file).resize(1600, 900).png().toFile(target);
    out.push(target);
  }
  await contactSheet(out, path.join(PREVIEW_DIR, '_sheet.png'), manifest);
  console.log(`[components] previews: ${out.length} + _sheet.png`);
}

async function contactSheet(files, outPath, manifest) {
  const cols = 5;
  const cellW = 400;
  const cellH = 225;
  const pad = 14;
  const labelH = 26;
  const rows = Math.ceil(files.length / cols);
  const width = cols * (cellW + pad) + pad;
  const height = rows * (cellH + labelH + pad) + pad;
  const composites = [];
  for (const [index, file] of files.entries()) {
    const col = index % cols;
    const row = Math.floor(index / cols);
    const left = pad + col * (cellW + pad);
    const top = pad + row * (cellH + labelH + pad);
    const img = await sharp(file).resize(cellW, cellH).png().toBuffer();
    composites.push({ input: img, left, top });
    const label = `c${String(index + 1).padStart(2, '0')} ${manifest.components[index]?.name ?? ''}`;
    const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${cellW}" height="${labelH}">
      <text x="2" y="19" font-family="Noto Sans SC" font-size="15" fill="#2B2B2B">${escapeXml(label)}</text></svg>`;
    composites.push({ input: Buffer.from(svg), left, top: top + cellH + 2 });
  }
  await sharp({ create: { width, height, channels: 3, background: '#F7F2E8' } })
    .composite(composites)
    .png()
    .toFile(outPath);
}

function escapeXml(s) {
  return String(s).replace(/[<>&'"]/g, (c) => ({ '<': '&lt;', '>': '&gt;', '&': '&amp;', "'": '&apos;', '"': '&quot;' }[c]));
}

main().catch((error) => {
  console.error('[components] failed:', error);
  process.exitCode = 1;
});
