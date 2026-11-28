export type BorderLineStyle = 'thin' | 'medium' | 'thick' | 'dashed' | 'dotted' | 'double';

export interface BorderSide {
  style: BorderLineStyle;
  /** CSS hex colour; black when absent. */
  color?: string;
}

export type HAlign = 'left' | 'center' | 'right' | 'justify';
export type VAlign = 'top' | 'middle' | 'bottom';

/** Cell formatting. Absent fields fall back to the column/row style, then the defaults. */
export interface CellStyle {
  font?: string;
  /** Points. */
  size?: number;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  /** Text colour (CSS hex). */
  color?: string;
  /** Background fill (CSS hex). */
  fill?: string;
  /** Excel number format code. */
  numFmt?: string;
  hAlign?: HAlign;
  vAlign?: VAlign;
  wrap?: boolean;
  indent?: number;
  borderTop?: BorderSide;
  borderBottom?: BorderSide;
  borderLeft?: BorderSide;
  borderRight?: BorderSide;
}

export type StyleKey = keyof CellStyle;

/** A style change: a value sets the field, `null` clears it. */
export type StylePatch = { [K in StyleKey]?: CellStyle[K] | null };

export const DEFAULT_FONT = 'Calibri';
export const DEFAULT_SIZE = 11;
export const STYLE_KEYS: StyleKey[] = [
  'font',
  'size',
  'bold',
  'italic',
  'underline',
  'strike',
  'color',
  'fill',
  'numFmt',
  'hAlign',
  'vAlign',
  'wrap',
  'indent',
  'borderTop',
  'borderBottom',
  'borderLeft',
  'borderRight',
];

/** Later styles win, field by field. */
export function mergeStyles(...styles: (CellStyle | undefined)[]): CellStyle {
  const out: CellStyle = {};
  for (const s of styles) if (s) Object.assign(out, s);
  return out;
}

/** Applies a patch; returns undefined when the result has no fields. */
export function patchStyle(
  base: CellStyle | undefined,
  patch: StylePatch | ((s: CellStyle) => StylePatch),
): CellStyle | undefined {
  const p = typeof patch === 'function' ? patch(base ?? {}) : patch;
  const out: Record<string, unknown> = { ...base };
  for (const [k, v] of Object.entries(p)) {
    if (v === null || v === undefined || v === '') delete out[k];
    else out[k] = v;
  }
  return isEmptyStyle(out as CellStyle) ? undefined : (out as CellStyle);
}

export function isEmptyStyle(s: CellStyle | undefined): boolean {
  if (!s) return true;
  for (const k in s) if ((s as Record<string, unknown>)[k] !== undefined) return false;
  return true;
}

function borderEq(a: BorderSide | undefined, b: BorderSide | undefined): boolean {
  if (!a || !b) return a === b;
  return a.style === b.style && (a.color ?? '') === (b.color ?? '');
}

export function styleEquals(a: CellStyle | undefined, b: CellStyle | undefined): boolean {
  const x = a ?? {};
  const y = b ?? {};
  for (const k of STYLE_KEYS) {
    if (k.startsWith('border')) {
      if (!borderEq(x[k] as BorderSide | undefined, y[k] as BorderSide | undefined)) return false;
    } else if (x[k] !== y[k]) return false;
  }
  return true;
}

/** Stable string identity for de-duplication. */
export function styleId(s: CellStyle | undefined): string {
  if (!s) return '';
  return JSON.stringify(STYLE_KEYS.map((k) => s[k] ?? null));
}

export const FONT_FALLBACK = '"Calibri", "Carlito", "Segoe UI", system-ui, sans-serif';

/** Font size in CSS px for a point size. */
export const ptToPx = (pt: number): number => (pt * 96) / 72;

/** Canvas/CSS font shorthand for a style at 100% zoom. */
export function cssFont(style: CellStyle, scale = 1): string {
  const size = ptToPx(style.size ?? DEFAULT_SIZE) * scale;
  const family = style.font && style.font !== DEFAULT_FONT ? `"${style.font}", ` : '';
  return `${style.italic ? 'italic ' : ''}${style.bold ? 'bold ' : ''}${size}px ${family}${FONT_FALLBACK}`;
}
