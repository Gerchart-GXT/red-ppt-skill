/**
 * Access layer for the prebuilt component library (assets/components/).
 *
 * The library is produced by `node scripts/prepare-components.mjs`:
 *   assets/components/components.pptx    35 cleaned slides, one per component
 *   assets/components/manifest.json      metadata + slots for every component
 *   assets/components/previews/cNN.png   1600x900 previews on the real background
 *
 * Contract: references/CONTRACT.md, section "Component library".
 */
import fs from 'node:fs';
import path from 'node:path';
import { ASSETS_DIR } from './palette.mjs';

export const COMPONENTS_DIR = path.join(ASSETS_DIR, 'components');
export const COMPONENTS_PPTX = path.join(COMPONENTS_DIR, 'components.pptx');
export const COMPONENTS_MANIFEST = path.join(COMPONENTS_DIR, 'manifest.json');
export const COMPONENTS_PREVIEW_DIR = path.join(COMPONENTS_DIR, 'previews');

let cache = null;

/** Load (and memoise) manifest.json. Throws a helpful error when the library was never built. */
export function loadManifest() {
  if (cache) return cache;
  if (!fs.existsSync(COMPONENTS_MANIFEST)) {
    throw new Error(
      `Component manifest missing at ${COMPONENTS_MANIFEST}. Run: node scripts/prepare-components.mjs`,
    );
  }
  const raw = JSON.parse(fs.readFileSync(COMPONENTS_MANIFEST, 'utf8'));
  const components = Array.isArray(raw.components) ? raw.components : [];
  const byId = new Map(components.map((c) => [c.id, c]));
  cache = { ...raw, components, byId };
  return cache;
}

/** Full component record (`{id,name,sourceIndex,pattern,...,slots}`) or `undefined`. */
export function getComponent(id) {
  return loadManifest().byId.get(String(id));
}

/** All component records, manifest order (c01 … c35). */
export function listComponents() {
  return loadManifest().components.slice();
}

/** Slots of one component (text and chart slots); throws on unknown id. */
export function listSlots(id) {
  const c = getComponent(id);
  if (!c) throw new Error(`Unknown component: ${id}`);
  return (c.slots || []).slice();
}

/** Absolute path of a slot's `box` converted to px helper is left to callers; here just the preview. */
export function componentPreviewPath(id) {
  const c = getComponent(id);
  const rel = (c && c.preview) || path.join('previews', `${id.slice(0, 3)}.png`);
  return path.join(COMPONENTS_DIR, rel);
}

/** Drop the memoised manifest (tests / rebuilds in one process). */
export function clearComponentCache() {
  cache = null;
}
