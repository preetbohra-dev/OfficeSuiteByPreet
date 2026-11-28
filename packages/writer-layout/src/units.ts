/**
 * The engine works in typographic points (1/72 inch) throughout, as floats.
 * OOXML stores most lengths in twips (1/20 pt) or EMUs; convert at the edges.
 */

export const POINTS_PER_INCH = 72;
export const TWIPS_PER_POINT = 20;
export const EMUS_PER_POINT = 12700;

export const twipsToPt = (twips: number): number => twips / TWIPS_PER_POINT;
export const ptToTwips = (pt: number): number => pt * TWIPS_PER_POINT;
export const emuToPt = (emu: number): number => emu / EMUS_PER_POINT;
export const inchToPt = (inch: number): number => inch * POINTS_PER_INCH;
export const cmToPt = (cm: number): number => (cm / 2.54) * POINTS_PER_INCH;
export const mmToPt = (mm: number): number => (mm / 25.4) * POINTS_PER_INCH;
export const pxToPt = (px: number, dpi = 96): number => (px / dpi) * POINTS_PER_INCH;
export const ptToPx = (pt: number, dpi = 96): number => (pt / POINTS_PER_INCH) * dpi;

/** Common page sizes in points, portrait. */
export const PAGE_SIZES = {
  letter: { width: 612, height: 792 },
  legal: { width: 612, height: 1008 },
  a4: { width: mmToPt(210), height: mmToPt(297) },
  a5: { width: mmToPt(148), height: mmToPt(210) },
} as const;

/** Tolerance for float comparisons when deciding whether content fits. */
export const EPSILON = 1e-6;
