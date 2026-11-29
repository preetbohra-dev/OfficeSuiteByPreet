import {
  formatGeneral,
  formatNumber,
  formatText,
  isError,
  parseNumberText,
  serialToDate,
  serialToTime,
  type Scalar,
} from '@workdeck/formula';

/** Number format categories shown in the ribbon and the Format Cells dialog. */
export type FormatCategory =
  | 'general'
  | 'number'
  | 'currency'
  | 'accounting'
  | 'shortDate'
  | 'longDate'
  | 'time'
  | 'percentage'
  | 'fraction'
  | 'scientific'
  | 'text'
  | 'custom';

export const FORMAT_PRESETS: Record<Exclude<FormatCategory, 'custom'>, string> = {
  general: 'General',
  number: '0.00',
  currency: '"$"#,##0.00',
  accounting: '_("$"* #,##0.00_);_("$"* \\(#,##0.00\\);_("$"* "-"??_);_(@_)',
  shortDate: 'm/d/yyyy',
  longDate: 'dddd, mmmm d, yyyy',
  time: 'h:mm:ss AM/PM',
  percentage: '0.00%',
  fraction: '# ?/?',
  scientific: '0.00E+00',
  text: '@',
};

export const CATEGORY_LABELS: Record<FormatCategory, string> = {
  general: 'General',
  number: 'Number',
  currency: 'Currency',
  accounting: 'Accounting',
  shortDate: 'Short Date',
  longDate: 'Long Date',
  time: 'Time',
  percentage: 'Percentage',
  fraction: 'Fraction',
  scientific: 'Scientific',
  text: 'Text',
  custom: 'Custom',
};

/** Built-in number formats by OOXML numFmtId. */
export const BUILTIN_FORMATS: Record<number, string> = {
  0: 'General',
  1: '0',
  2: '0.00',
  3: '#,##0',
  4: '#,##0.00',
  9: '0%',
  10: '0.00%',
  11: '0.00E+00',
  12: '# ?/?',
  13: '# ??/??',
  14: 'm/d/yyyy',
  15: 'd-mmm-yy',
  16: 'd-mmm',
  17: 'mmm-yy',
  18: 'h:mm AM/PM',
  19: 'h:mm:ss AM/PM',
  20: 'h:mm',
  21: 'h:mm:ss',
  22: 'm/d/yyyy h:mm',
  37: '#,##0 ;(#,##0)',
  38: '#,##0 ;[Red](#,##0)',
  39: '#,##0.00;(#,##0.00)',
  40: '#,##0.00;[Red](#,##0.00)',
  45: 'mm:ss',
  46: '[h]:mm:ss',
  47: 'mmss.0',
  48: '##0.0E+0',
  49: '@',
};

function splitSections(format: string): string[] {
  const out: string[] = [];
  let cur = '';
  for (let i = 0; i < format.length; i++) {
    const ch = format[i]!;
    if (ch === '"') {
      const end = format.indexOf('"', i + 1);
      const stop = end < 0 ? format.length : end;
      cur += format.slice(i, stop + 1);
      i = stop;
    } else if (ch === '\\') {
      cur += format.slice(i, i + 2);
      i++;
    } else if (ch === ';') {
      out.push(cur);
      cur = '';
    } else cur += ch;
  }
  out.push(cur);
  return out;
}

function unquoted(section: string): string {
  return section.replace(/"[^"]*"/g, '').replace(/\\./g, '');
}

const COLORS: Record<string, string> = {
  black: '#000000',
  blue: '#0000FF',
  cyan: '#00FFFF',
  green: '#00FF00',
  magenta: '#FF00FF',
  red: '#FF0000',
  white: '#FFFFFF',
  yellow: '#FFFF00',
};

function sectionFor(value: number, sections: string[]): string {
  if (value < 0 && sections.length >= 2 && sections[1] !== '') return sections[1]!;
  if (value === 0 && sections.length >= 3) return sections[2]!;
  return sections[0]!;
}

export function isDateFormat(format: string | undefined): boolean {
  if (!format) return false;
  const s = unquoted(splitSections(format)[0]!).replace(/\[[^\]]*\]/g, '');
  return /[ymdhs]/i.test(s) && !/^general$/i.test(s.trim());
}

export function isTextFormat(format: string | undefined): boolean {
  return !!format && format.trim() === '@';
}

function gcd(a: number, b: number): number {
  return b ? gcd(b, a % b) : a;
}

/** Formats `# ?/?`-style fractions (Excel's best approximation with N denominator digits). */
function formatFraction(value: number, section: string): string | undefined {
  const m = /^(#*\s*[#0?]*\s+)?([#0?]+)\/([#0?]+|\d+)$/.exec(unquoted(section).trim());
  if (!m) return undefined;
  const whole = m[1] !== undefined;
  const denSpec = m[3]!;
  const sign = value < 0 ? '-' : '';
  const v = Math.abs(value);
  const intPart = whole ? Math.floor(v) : 0;
  const frac = v - intPart;
  let num = 0;
  let den = 1;
  if (/^\d+$/.test(denSpec)) {
    den = Number(denSpec);
    num = Math.round(frac * den);
  } else {
    const maxDen = 10 ** denSpec.length - 1;
    let best = Infinity;
    for (let d = 1; d <= maxDen; d++) {
      const n = Math.round(frac * d);
      const err = Math.abs(frac - n / d);
      if (err < best - 1e-12) {
        best = err;
        num = n;
        den = d;
      }
    }
    const g = gcd(num, den) || 1;
    num /= g;
    den /= g;
  }
  let ip = intPart;
  if (num === den && whole) {
    ip += 1;
    num = 0;
  }
  if (num === 0) return sign + String(ip);
  return `${sign}${whole && ip ? ip + ' ' : ''}${num}/${den}`;
}

export interface DisplayValue {
  text: string;
  /** Colour from a `[Red]`-style code. */
  color?: string;
  /** Numbers (and dates) align right under General alignment. */
  kind: 'number' | 'text' | 'boolean' | 'error' | 'blank';
}

/** Formats a cell value with its number format, the way the grid displays it. */
export function formatValue(value: Scalar, format?: string): DisplayValue {
  if (value === null) return { text: '', kind: 'blank' };
  if (typeof value === 'boolean') return { text: value ? 'TRUE' : 'FALSE', kind: 'boolean' };
  if (isError(value)) return { text: value.code, kind: 'error' };
  if (typeof value === 'string') {
    if (format && format.includes('@')) return { text: formatText(value, format), kind: 'text' };
    return { text: value, kind: 'text' };
  }
  if (!Number.isFinite(value)) return { text: '#NUM!', kind: 'error' };
  if (!format || /^general$/i.test(format.trim())) {
    return { text: formatGeneral(value), kind: 'number' };
  }
  const sections = splitSections(format);
  const section = sectionFor(value, sections);
  const colorMatch = /\[(black|blue|cyan|green|magenta|red|white|yellow)\]/i.exec(section);
  const color = colorMatch ? COLORS[colorMatch[1]!.toLowerCase()] : undefined;
  let text: string;
  try {
    const fraction = /\?\/|#\/|\/[?#\d]/.test(unquoted(section))
      ? formatFraction(sections.length > 1 && value < 0 ? -value : value, section)
      : undefined;
    text = fraction ?? formatNumber(value, format);
  } catch {
    text = formatGeneral(value);
  }
  return color ? { text, color, kind: 'number' } : { text, kind: 'number' };
}

/** Best-guess category of a format code. */
export function formatCategory(format: string | undefined): FormatCategory {
  if (!format || /^general$/i.test(format)) return 'general';
  for (const [cat, code] of Object.entries(FORMAT_PRESETS)) {
    if (code === format) return cat as FormatCategory;
  }
  const s = unquoted(splitSections(format)[0]!);
  if (format.trim() === '@') return 'text';
  if (format.includes('* ')) return 'accounting';
  if (/E[+-]/i.test(s)) return 'scientific';
  if (s.includes('%')) return 'percentage';
  if (/\?\/|#\/|\/[?#\d]/.test(s)) return 'fraction';
  if (isDateFormat(format)) {
    return /[hs]/i.test(s.replace(/\[[^\]]*\]/g, '')) && !/[dy]/i.test(s) ? 'time' : 'shortDate';
  }
  if (/[$€£¥]/.test(format)) return 'currency';
  if (/^[#0,.]+$/.test(s.replace(/\[[^\]]*\]/g, ''))) return 'number';
  return 'custom';
}

/** Builds a format code for a category with options (Format Cells dialog). */
export function buildFormat(
  category: FormatCategory,
  opts: { decimals?: number; thousands?: boolean; symbol?: string; negativeRed?: boolean } = {},
): string {
  const d = opts.decimals ?? 2;
  const dec = d > 0 ? '.' + '0'.repeat(d) : '';
  const sym = opts.symbol ?? '$';
  const q = sym ? `"${sym}"` : '';
  switch (category) {
    case 'number': {
      const base = (opts.thousands ? '#,##0' : '0') + dec;
      return opts.negativeRed ? `${base};[Red]-${base}` : base;
    }
    case 'currency': {
      const base = `${q}#,##0${dec}`;
      return opts.negativeRed ? `${base};[Red]-${base}` : base;
    }
    case 'accounting':
      return `_(${q}* #,##0${dec}_);_(${q}* \\(#,##0${dec}\\);_(${q}* "-"${'?'.repeat(Math.max(d, 0))}_);_(@_)`;
    case 'percentage':
      return `0${dec}%`;
    case 'scientific':
      return `0${dec}E+00`;
    case 'custom':
      return 'General';
    default:
      return FORMAT_PRESETS[category];
  }
}

function adjustSection(section: string, delta: number): string {
  // Mask quoted text so we only edit placeholders.
  const masks: string[] = [];
  const masked = section.replace(/"[^"]*"|\\./g, (m) => {
    masks.push(m);
    return String.fromCharCode(0xe000 + masks.length - 1);
  });
  const re = /([#0?,]*[0#?])(\.([0#?]*))?/;
  const m = re.exec(masked);
  if (!m) return section;
  const intPart = m[1]!;
  const frac = m[3] ?? '';
  let next: string;
  if (delta > 0) next = `${intPart}.${frac}0`;
  else if (frac.length > 1) next = `${intPart}.${frac.slice(0, -1)}`;
  else next = intPart;
  const out = masked.slice(0, m.index) + next + masked.slice(m.index + m[0].length);
  return out.replace(/[-]/g, (ch) => masks[ch.charCodeAt(0) - 0xe000]!);
}

/** Increase (+1) or decrease (-1) the decimals of a format, Excel style. */
export function adjustDecimals(format: string | undefined, delta: 1 | -1, value?: Scalar): string {
  if (!format || /^general$/i.test(format)) {
    let digits = 0;
    if (typeof value === 'number') {
      const t = formatGeneral(value);
      const dot = t.indexOf('.');
      digits = dot >= 0 && !/E/.test(t) ? t.length - dot - 1 : 0;
    }
    const n = Math.max(0, digits + delta);
    return n > 0 ? `0.${'0'.repeat(n)}` : '0';
  }
  if (isDateFormat(format) || format === '@') return format;
  return splitSections(format)
    .map((s) => adjustSection(s, delta))
    .join(';');
}

/** Raw cell content as entered: literals, or formula text starting with `=`. */
export type CellInput = number | string | boolean;

export interface ParsedInput {
  input: CellInput | null;
  /** Format implied by the typed text (e.g. `5%` → `0%`), applied when the cell is General. */
  impliedFormat?: string;
}

/**
 * Text that starts with `=` but is not a formula (typed with an apostrophe, imported from
 * CSV) is stored with this marker so the engine does not evaluate it.
 */
export const LITERAL_MARK = '';

/** Stores text as a literal, marking it when it would otherwise read as a formula. */
export function literalText(text: string): string {
  return text.startsWith('=') && text.length > 1 ? LITERAL_MARK + text : text;
}

/** Strips the literal marker from a stored value. */
export function unmarkLiteral<T>(v: T): T {
  return (typeof v === 'string' && v.startsWith(LITERAL_MARK) ? v.slice(1) : v) as T;
}

const PLAIN_NUMBER = /^[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$/;

/** Converts typed text into a cell value, the way Excel does on Enter. */
export function parseUserInput(text: string, format?: string): ParsedInput {
  if (text === '') return { input: null };
  if (text.startsWith("'")) return { input: literalText(text.slice(1)) };
  if (isTextFormat(format)) return { input: literalText(text) };
  if (text.startsWith('=') && text.length > 1) return { input: text };
  const t = text.trim();
  if (/^true$/i.test(t)) return { input: true };
  if (/^false$/i.test(t)) return { input: false };
  if (PLAIN_NUMBER.test(t)) return { input: Number(t) };
  const n = parseNumberText(t);
  if (n === undefined) return { input: text };
  const decimals = (/\.(\d+)/.exec(t)?.[1] ?? '').length;
  const dec = decimals ? '.' + '0'.repeat(Math.min(decimals, 2)) : '';
  let impliedFormat: string | undefined;
  if (t.endsWith('%')) impliedFormat = `0${dec}%`;
  else if (/^[-(]?\$/.test(t)) impliedFormat = `"$"#,##0${dec}`;
  else if (/^[+-]?\d{1,3}(,\d{3})+(\.\d*)?$/.test(t)) impliedFormat = `#,##0${dec}`;
  else if (/^\d{1,2}:\d{2}(:\d{2})?\s*[ap]m?$/i.test(t))
    impliedFormat = t.split(':').length > 2 ? 'h:mm:ss AM/PM' : 'h:mm AM/PM';
  else if (/^\d{1,2}:\d{2}(:\d{2}(\.\d+)?)?$/.test(t))
    impliedFormat = t.split(':').length > 2 ? 'h:mm:ss' : 'h:mm';
  else if (/[/a-z-]/i.test(t)) impliedFormat = /\d:\d/.test(t) ? 'm/d/yyyy h:mm' : 'm/d/yyyy';
  return { input: n, impliedFormat };
}

/** Text shown when editing a literal cell (F2 / formula bar). */
export function editTextFor(value: CellInput | null, format?: string): string {
  if (value === null) return '';
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
  if (typeof value === 'string') {
    if (value.startsWith(LITERAL_MARK)) return "'" + value.slice(1);
    if (value.startsWith('=')) return value;
    // Text that would otherwise parse as something else keeps its apostrophe.
    const reparsed = parseUserInput(value, format).input;
    return typeof reparsed === 'string' || isTextFormat(format) ? value : `'${value}`;
  }
  if (format && isDateFormat(format)) {
    const hasTime = /[hs]/i.test(format.replace(/"[^"]*"/g, ''));
    const hasDate = /[dy]/i.test(format.replace(/"[^"]*"/g, '')) || /m[^m]*\//.test(format);
    const d = serialToDate(Math.floor(value));
    const t = serialToTime(value);
    const date = `${d.month}/${d.day}/${d.year}`;
    const pad = (n: number) => String(n).padStart(2, '0');
    const h12 = t.hour % 12 || 12;
    const time = `${h12}:${pad(t.minute)}:${pad(t.second)} ${t.hour < 12 ? 'AM' : 'PM'}`;
    if (hasDate && hasTime) return `${date} ${time}`;
    if (hasTime && !hasDate) return time;
    return date;
  }
  if (format && unquoted(splitSections(format)[0]!).includes('%')) {
    return formatGeneral(Number((value * 100).toPrecision(15))) + '%';
  }
  return formatGeneral(value);
}
