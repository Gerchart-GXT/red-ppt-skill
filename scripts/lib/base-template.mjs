/**
 * Neutral base deck for every build.
 *
 * A build target needs a presentation, not a blank file: one slide master, one
 * empty `Blank` layout, the skill palette as theme colours and Microsoft YaHei
 * on both font schemes. Everything visible is drawn natively per slide (or is
 * the rendered paper plate), so the template must carry no decoration at all.
 *
 * The deck is generated on demand into assets/components/base.pptx and reused;
 * it is a build artefact, not a hand-maintained file.
 */
import fs from 'node:fs';
import path from 'node:path';
import * as K from '@office-kit/pptx';
import { savePresentationToFile } from '@office-kit/pptx/node';
import { ASSETS_DIR, PALETTE } from './palette.mjs';

export const BASE_DIR = path.join(ASSETS_DIR, 'components');
export const BASE_TEMPLATE = path.join(BASE_DIR, 'base.pptx');

const FONT = 'Microsoft YaHei';

/** Theme colours: paper background, ink text, lacquer + gold + navy accents. */
export const THEME = Object.freeze({
  name: 'Paper & Lacquer',
  dark1: '#2B2B2B',
  light1: PALETTE.ivory,
  dark2: PALETTE.navy,
  light2: '#E8DFCF',
  accent1: PALETTE.red500,
  accent2: PALETTE.gold,
  accent3: PALETTE.navy,
  accent4: PALETTE.red700,
  accent5: PALETTE.red800,
  accent6: PALETTE.gold2,
  hyperlink: PALETTE.navy,
  followedHyperlink: PALETTE.red700,
});

/**
 * Build the base template at `out`.
 * @param {string} [out]
 * @returns {Promise<string>} the written path
 */
export async function buildBaseTemplate(out = BASE_TEMPLATE) {
  const pres = K.createPresentation();
  K.setSlideSize(pres, K.SLIDE_SIZE_16_9);

  K.setPresentationTheme(pres, THEME);
  K.setPresentationFonts(pres, {
    majorLatin: FONT,
    majorEastAsian: FONT,
    majorComplexScript: FONT,
    minorLatin: FONT,
    minorEastAsian: FONT,
    minorComplexScript: FONT,
  });

  // One layout only: the blank one. Anything else would render inherited
  // placeholders that the build never fills.
  const layouts = K.getSlideLayouts(pres);
  const blank = layouts.find((l) => K.getSlideLayoutType(l) === 'blank') || layouts[0];
  if (!blank) throw new Error('base template: office-kit produced no slide layouts');
  for (const layout of layouts) {
    if (layout !== blank) K.removeSlideLayout(layout);
  }
  K.setSlideLayoutName(blank, 'Blank');

  K.setCoreProperties(pres, {
    title: 'Red paper deck template',
    author: '',
    company: '',
    created: '2000-01-01T00:00:00Z',
    modified: '2000-01-01T00:00:00Z',
  });

  fs.mkdirSync(path.dirname(out), { recursive: true });
  await savePresentationToFile(pres, out);
  return out;
}

/** Path of the base deck, generating it when missing or when `force` is set. */
export async function ensureBaseTemplate({ force = false } = {}) {
  if (!force && fs.existsSync(BASE_TEMPLATE)) return BASE_TEMPLATE;
  return buildBaseTemplate(BASE_TEMPLATE);
}

/** The single blank layout of a loaded base deck. */
export function blankLayout(pres) {
  const layouts = K.getSlideLayouts(pres);
  const blank = layouts.find((l) => K.getSlideLayoutType(l) === 'blank');
  if (!blank) throw new Error('base template has no blank layout; regenerate assets/components/base.pptx');
  return blank;
}
