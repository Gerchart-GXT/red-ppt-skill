/**
 * Shared palette, canvas geometry and asset locations.
 * Everything is expressed in the 1920x1080 design space; converters are
 * provided for the OOXML (EMU) units used by pptx writers.
 */
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const LIB_DIR = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.resolve(LIB_DIR, '..', '..');

export const ASSETS_DIR = path.join(ROOT, 'assets');
export const FONTS_DIR = path.join(ASSETS_DIR, 'fonts');
export const MOTIFS_DIR = path.join(ASSETS_DIR, 'motifs');

/** Lacquer reds, antique gold, warm paper and ink navy. */
export const PALETTE = Object.freeze({
  red500: '#B51D25',
  red600: '#A82026',
  red700: '#8E1B1F',
  red800: '#6E1013',
  red900: '#4A0A0C',
  red950: '#330507',
  gold: '#C9A227',
  gold2: '#E3C36A',
  ivory: '#F7F2E8',
  paper: '#F7F2E8',
  navy: '#1F3A5F',
});

/** Design canvas and the width of the lacquer frame. */
export const CANVAS = Object.freeze({ w: 1920, h: 1080, frame: 44 });

/** Content safe area (inside the frame, leaving room for the footer rule). */
export const SAFE = Object.freeze({
  left: 110,
  right: 110,
  top: 90,
  bottom: 70,
  footerY: 994,
});

/** Fonts shipped with the skill, ordered for deterministic loading. */
export const FONT_FILES = Object.freeze([
  path.join(FONTS_DIR, 'MaShanZheng-Regular.ttf'),
  path.join(FONTS_DIR, 'ZhiMangXing-Regular.ttf'),
  path.join(FONTS_DIR, 'LongCang-Regular.ttf'),
  path.join(FONTS_DIR, 'LiuJianMaoCao-Regular.ttf'),
  path.join(FONTS_DIR, 'ZCOOLXiaoWei-Regular.ttf'),
  path.join(FONTS_DIR, 'ZCOOLQingKeHuangYou-Regular.ttf'),
  path.join(FONTS_DIR, 'NotoSerifSC-Regular.otf'),
  path.join(FONTS_DIR, 'NotoSerifSC-Bold.otf'),
  path.join(FONTS_DIR, 'NotoSansSC-Regular.otf'),
  path.join(FONTS_DIR, 'NotoSansSC-Bold.otf'),
]);

/** CSS pixel to English Metric Unit (1 px = 9525 EMU at 96 dpi / 6350 at 144). */
export function px2emu(px) {
  return Math.round(px * 6350);
}
