import { ANY_NS, NS } from '../namespaces';
import { el, findChild, findChildren, getAttribute, type XmlElement } from '../xml';
import type {
  XlsxAlignment,
  XlsxBorder,
  XlsxBorderSide,
  XlsxBorderStyle,
  XlsxCellFormat,
  XlsxColor,
  XlsxFont,
} from './model';

const X = ANY_NS.x;
const A = ANY_NS.a;

/** Built-in number formats by id (ECMA-376 Part 1, 18.8.30). */
export const BUILTIN_NUM_FMTS: Record<number, string> = {
  0: 'General',
  1: '0',
  2: '0.00',
  3: '#,##0',
  4: '#,##0.00',
  // 5-8 and 41-44 depend on the locale; these are the en-US forms.
  5: '"$"#,##0_);\\("$"#,##0\\)',
  6: '"$"#,##0_);[Red]\\("$"#,##0\\)',
  7: '"$"#,##0.00_);\\("$"#,##0.00\\)',
  8: '"$"#,##0.00_);[Red]\\("$"#,##0.00\\)',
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
  41: '_(* #,##0_);_(* \\(#,##0\\);_(* "-"_);_(@_)',
  42: '_("$"* #,##0_);_("$"* \\(#,##0\\);_("$"* "-"_);_(@_)',
  43: '_(* #,##0.00_);_(* \\(#,##0.00\\);_(* "-"??_);_(@_)',
  44: '_("$"* #,##0.00_);_("$"* \\(#,##0.00\\);_("$"* "-"??_);_(@_)',
  45: 'mm:ss',
  46: '[h]:mm:ss',
  47: 'mmss.0',
  48: '##0.0E+0',
  49: '@',
};

/** Office 2013+ default theme colours in `theme="n"` order (lt1, dk1, lt2, dk2, accents, links). */
export const DEFAULT_THEME_COLORS = [
  'FFFFFF',
  '000000',
  'E7E6E6',
  '44546A',
  '4472C4',
  'ED7D31',
  'A5A5A5',
  'FFC000',
  '5B9BD5',
  '70AD47',
  '0563C1',
  '954F72',
];

/** Legacy indexed palette (indices 0-63). */
const INDEXED =
  '000000FFFFFFFF000000FF000000FFFFFF00FF00FF00FFFF000000FFFFFFFF000000FF000000FFFFFF00FF00FF00FFFF' +
  '800000008000000080808000800080008080C0C0C0808080' +
  '9999FF993366FFFFCCCCFFFF660066FF80800066CCCCCCFF000080FF00FFFFFF0000FFFF800080800000008080' +
  '0000FF00CCFFCCFFFFCCFFCCFFFF99FF99FFCC99CCCC99FFFFCC993366FF33CCCC99CC00FFCC00FF9900FF6600' +
  '666699969696003366339966003300333300993300993366333399333333';

function indexedColor(i: number): string | undefined {
  if (i === 64) return '000000';
  if (i === 65) return 'FFFFFF';
  const hex = INDEXED.slice(i * 6, i * 6 + 6);
  return hex.length === 6 ? hex : undefined;
}

function applyTint(hex: string, tint: number): string {
  if (!tint) return hex;
  const [r, g, b] = [0, 2, 4].map((i) => parseInt(hex.slice(i, i + 2), 16) / 255) as [
    number,
    number,
    number,
  ];
  const max = Math.max(r, g, b);
  const min = Math.min(r, g, b);
  let h = 0;
  let s = 0;
  let l = (max + min) / 2;
  if (max !== min) {
    const d = max - min;
    s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
    h = max === r ? (g - b) / d + (g < b ? 6 : 0) : max === g ? (b - r) / d + 2 : (r - g) / d + 4;
    h /= 6;
  }
  l = tint < 0 ? l * (1 + tint) : l * (1 - tint) + tint;
  const hue = (p: number, q: number, t: number) => {
    let x = t;
    if (x < 0) x += 1;
    if (x > 1) x -= 1;
    if (x < 1 / 6) return p + (q - p) * 6 * x;
    if (x < 1 / 2) return q;
    if (x < 2 / 3) return p + (q - p) * (2 / 3 - x) * 6;
    return p;
  };
  let rr = l;
  let gg = l;
  let bb = l;
  if (s) {
    const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
    const p = 2 * l - q;
    rr = hue(p, q, h + 1 / 3);
    gg = hue(p, q, h);
    bb = hue(p, q, h - 1 / 3);
  }
  return [rr, gg, bb]
    .map((v) =>
      Math.round(Math.min(1, Math.max(0, v)) * 255)
        .toString(16)
        .padStart(2, '0'),
    )
    .join('')
    .toUpperCase();
}

/** Resolves a `<color>`-like element (rgb, theme+tint, indexed) to `#RRGGBB`. */
export function readColor(
  c: XmlElement | undefined,
  theme: string[] = DEFAULT_THEME_COLORS,
): XlsxColor | undefined {
  if (!c) return undefined;
  let hex: string | undefined;
  const rgb = getAttribute(c, 'rgb');
  const themeIdx = getAttribute(c, 'theme');
  const indexed = getAttribute(c, 'indexed');
  if (rgb) hex = rgb.length === 8 ? rgb.slice(2) : rgb;
  else if (themeIdx !== undefined) hex = theme[Number(themeIdx)];
  else if (indexed !== undefined) hex = indexedColor(Number(indexed));
  if (!hex || !/^[0-9A-Fa-f]{6}$/.test(hex)) return undefined;
  const tint = Number(getAttribute(c, 'tint') ?? 0);
  return '#' + applyTint(hex.toUpperCase(), tint);
}

/** Reads the colour scheme from a theme part, in `theme="n"` order. */
export function readThemeColors(theme: XmlElement | undefined): string[] {
  if (!theme) return DEFAULT_THEME_COLORS;
  const elements = findChild(theme, A, 'themeElements');
  const scheme = elements && findChild(elements, A, 'clrScheme');
  if (!scheme) return DEFAULT_THEME_COLORS;
  const get = (name: string): string | undefined => {
    const e = findChild(scheme, A, name);
    if (!e) return undefined;
    const srgb = findChild(e, A, 'srgbClr');
    if (srgb) return getAttribute(srgb, 'val');
    const sys = findChild(e, A, 'sysClr');
    return sys ? getAttribute(sys, 'lastClr') : undefined;
  };
  const order = [
    'lt1',
    'dk1',
    'lt2',
    'dk2',
    'accent1',
    'accent2',
    'accent3',
    'accent4',
    'accent5',
    'accent6',
    'hlink',
    'folHlink',
  ];
  return order.map((n, i) => get(n)?.toUpperCase() ?? DEFAULT_THEME_COLORS[i]!);
}

const bool = (e: XmlElement | undefined): boolean | undefined => {
  if (!e) return undefined;
  const v = getAttribute(e, 'val');
  return v === undefined || v === '1' || v === 'true';
};

function readFont(f: XmlElement, theme: string[]): XlsxFont {
  const font: XlsxFont = {};
  const name = findChild(f, X, 'name');
  if (name) font.name = getAttribute(name, 'val');
  const sz = findChild(f, X, 'sz');
  if (sz) font.size = Number(getAttribute(sz, 'val'));
  if (bool(findChild(f, X, 'b'))) font.bold = true;
  if (bool(findChild(f, X, 'i'))) font.italic = true;
  if (bool(findChild(f, X, 'strike'))) font.strike = true;
  const u = findChild(f, X, 'u');
  if (u && getAttribute(u, 'val') !== 'none') font.underline = true;
  const color = readColor(findChild(f, X, 'color'), theme);
  if (color) font.color = color;
  return font;
}

function readFill(f: XmlElement, theme: string[]): XlsxColor | undefined {
  const p = findChild(f, X, 'patternFill');
  if (p) {
    const type = getAttribute(p, 'patternType');
    if (!type || type === 'none' || type === 'gray125') {
      // A dxf fill may omit patternType and still carry a bgColor.
      if (type) return undefined;
    }
    return (
      readColor(findChild(p, X, 'fgColor'), theme) ?? readColor(findChild(p, X, 'bgColor'), theme)
    );
  }
  const g = findChild(f, X, 'gradientFill');
  if (g) {
    const stop = findChild(g, X, 'stop');
    return stop ? readColor(findChild(stop, X, 'color'), theme) : undefined;
  }
  return undefined;
}

function readBorder(b: XmlElement, theme: string[]): XlsxBorder {
  const out: XlsxBorder = {};
  for (const side of ['left', 'right', 'top', 'bottom'] as const) {
    const e =
      findChild(b, X, side) ??
      (side === 'left'
        ? findChild(b, X, 'start')
        : side === 'right'
          ? findChild(b, X, 'end')
          : undefined);
    const style = e && getAttribute(e, 'style');
    if (!e || !style || style === 'none') continue;
    const s: XlsxBorderSide = { style: style as XlsxBorderStyle };
    const color = readColor(findChild(e, X, 'color'), theme);
    if (color) s.color = color;
    out[side] = s;
  }
  return out;
}

function readAlignment(a: XmlElement | undefined): XlsxAlignment | undefined {
  if (!a) return undefined;
  const out: XlsxAlignment = {};
  const h = getAttribute(a, 'horizontal');
  const v = getAttribute(a, 'vertical');
  if (h) out.horizontal = h as XlsxAlignment['horizontal'];
  if (v) out.vertical = v as XlsxAlignment['vertical'];
  const wrap = getAttribute(a, 'wrapText');
  if (wrap === '1' || wrap === 'true') out.wrapText = true;
  const indent = Number(getAttribute(a, 'indent') ?? 0);
  if (indent) out.indent = indent;
  return Object.keys(out).length ? out : undefined;
}

function isEmptyFont(f: XlsxFont): boolean {
  return Object.keys(f).length === 0;
}

export interface ParsedStyles {
  formats: XlsxCellFormat[];
  /** Differential formats used by conditional formatting. */
  dxfs: XlsxCellFormat[];
}

/** Resolves `styles.xml` into one flat format per `cellXfs` entry. */
export function readStyles(root: XmlElement | undefined, theme: string[]): ParsedStyles {
  if (!root) return { formats: [{}], dxfs: [] };
  const numFmts = new Map<number, string>();
  const nf = findChild(root, X, 'numFmts');
  for (const n of nf ? findChildren(nf, X, 'numFmt') : []) {
    numFmts.set(Number(getAttribute(n, 'numFmtId')), getAttribute(n, 'formatCode') ?? 'General');
  }
  const list = (parent: string, child: string) => {
    const p = findChild(root, X, parent);
    return p ? findChildren(p, X, child) : [];
  };
  const fonts = list('fonts', 'font').map((f) => readFont(f, theme));
  const fills = list('fills', 'fill').map((f) => readFill(f, theme));
  const borders = list('borders', 'border').map((b) => readBorder(b, theme));
  const defaultFont = fonts[0] ?? {};
  const formats = list('cellXfs', 'xf').map((xf): XlsxCellFormat => {
    const out: XlsxCellFormat = {};
    const numFmtId = Number(getAttribute(xf, 'numFmtId') ?? 0);
    const code = numFmts.get(numFmtId) ?? BUILTIN_NUM_FMTS[numFmtId];
    if (code && code !== 'General') out.numFmt = code;
    const font = fonts[Number(getAttribute(xf, 'fontId') ?? 0)];
    if (font) {
      // Only keep what differs from the workbook default font.
      const diff: XlsxFont = {};
      for (const k of Object.keys(font) as (keyof XlsxFont)[]) {
        if (font[k] !== defaultFont[k]) (diff as Record<string, unknown>)[k] = font[k];
      }
      if (!isEmptyFont(diff)) out.font = diff;
    }
    const fill = fills[Number(getAttribute(xf, 'fillId') ?? 0)];
    if (fill) out.fill = fill;
    const border = borders[Number(getAttribute(xf, 'borderId') ?? 0)];
    if (border && Object.keys(border).length) out.border = border;
    const alignment = readAlignment(findChild(xf, X, 'alignment'));
    if (alignment) out.alignment = alignment;
    return out;
  });
  if (!formats.length) formats.push({});
  const dxfs = list('dxfs', 'dxf').map((d): XlsxCellFormat => {
    const out: XlsxCellFormat = {};
    const font = findChild(d, X, 'font');
    if (font) {
      const f = readFont(font, theme);
      if (!isEmptyFont(f)) out.font = f;
    }
    const fill = findChild(d, X, 'fill');
    if (fill) {
      const p = fill && findChild(fill, X, 'patternFill');
      const c =
        p &&
        (readColor(findChild(p, X, 'bgColor'), theme) ??
          readColor(findChild(p, X, 'fgColor'), theme));
      if (c) out.fill = c;
    }
    const nfe = findChild(d, X, 'numFmt');
    if (nfe) out.numFmt = getAttribute(nfe, 'formatCode');
    const border = findChild(d, X, 'border');
    if (border) {
      const b = readBorder(border, theme);
      if (Object.keys(b).length) out.border = b;
    }
    return out;
  });
  return { formats, dxfs };
}

/** Default font of a written workbook. */
export const DEFAULT_FONT: XlsxFont = { name: 'Calibri', size: 11 };

const argb = (c: XlsxColor) => 'FF' + c.replace('#', '').toUpperCase();

function fontXml(f: XlsxFont): XmlElement {
  const font = { ...DEFAULT_FONT, ...f };
  return el(
    'font',
    {},
    font.bold && el('b'),
    font.italic && el('i'),
    font.strike && el('strike'),
    font.underline && el('u'),
    el('sz', { val: font.size }),
    font.color ? el('color', { rgb: argb(font.color) }) : el('color', { theme: 1 }),
    el('name', { val: font.name }),
    el('family', { val: 2 }),
    font.name === 'Calibri' && el('scheme', { val: 'minor' }),
  );
}

function fillXml(color: XlsxColor | undefined): XmlElement {
  if (!color) return el('fill', {}, el('patternFill', { patternType: 'none' }));
  return el(
    'fill',
    {},
    el(
      'patternFill',
      { patternType: 'solid' },
      el('fgColor', { rgb: argb(color) }),
      el('bgColor', { indexed: 64 }),
    ),
  );
}

function borderXml(b: XlsxBorder | undefined): XmlElement {
  const side = (name: keyof XlsxBorder) => {
    const s = b?.[name];
    if (!s) return el(name);
    return el(
      name,
      { style: s.style },
      el('color', s.color ? { rgb: argb(s.color) } : { indexed: 64 }),
    );
  };
  return el('border', {}, side('left'), side('right'), side('top'), side('bottom'), el('diagonal'));
}

function alignmentXml(a: XlsxAlignment | undefined): XmlElement | undefined {
  if (!a) return undefined;
  return el('alignment', {
    horizontal: a.horizontal,
    vertical: a.vertical,
    wrapText: a.wrapText ? 1 : undefined,
    indent: a.indent || undefined,
  });
}

/**
 * Builds `styles.xml` for the given formats. `formats[i]` becomes `cellXfs[i]`, so cells
 * write `s="i"`; `formats[0]` should be the default (empty) format. `dxfs` become the
 * differential formats referenced by conditional formatting rules.
 */
export function buildStyles(formats: XlsxCellFormat[], dxfs: XlsxCellFormat[] = []): XmlElement {
  const list = formats.length ? formats : [{}];
  const numFmtIds = new Map<string, number>();
  const builtinByCode = new Map(
    Object.entries(BUILTIN_NUM_FMTS).map(([id, code]) => [code, Number(id)]),
  );
  const customFmts: XmlElement[] = [];
  const numFmtId = (code: string | undefined): number => {
    if (!code || code === 'General') return 0;
    const builtin = builtinByCode.get(code);
    if (builtin !== undefined) return builtin;
    let id = numFmtIds.get(code);
    if (id === undefined) {
      id = 164 + numFmtIds.size;
      numFmtIds.set(code, id);
      customFmts.push(el('numFmt', { numFmtId: id, formatCode: code }));
    }
    return id;
  };
  const intern = (items: string[], els: XmlElement[], key: string, make: () => XmlElement) => {
    let i = items.indexOf(key);
    if (i < 0) {
      i = items.length;
      items.push(key);
      els.push(make());
    }
    return i;
  };
  const fontKeys: string[] = [JSON.stringify({})];
  const fontEls: XmlElement[] = [fontXml({})];
  const fillKeys: string[] = ['none', 'gray125'];
  const fillEls: XmlElement[] = [
    fillXml(undefined),
    el('fill', {}, el('patternFill', { patternType: 'gray125' })),
  ];
  const borderKeys: string[] = [JSON.stringify({})];
  const borderEls: XmlElement[] = [borderXml(undefined)];
  const xfs = list.map((f) => {
    const fontId = f.font
      ? intern(fontKeys, fontEls, JSON.stringify(f.font), () => fontXml(f.font!))
      : 0;
    const fillId = f.fill ? intern(fillKeys, fillEls, f.fill, () => fillXml(f.fill)) : 0;
    const borderId =
      f.border && Object.keys(f.border).length
        ? intern(borderKeys, borderEls, JSON.stringify(f.border), () => borderXml(f.border))
        : 0;
    const nf = numFmtId(f.numFmt);
    const alignment = alignmentXml(f.alignment);
    return el(
      'xf',
      {
        numFmtId: nf,
        fontId,
        fillId,
        borderId,
        xfId: 0,
        applyNumberFormat: nf ? 1 : undefined,
        applyFont: fontId ? 1 : undefined,
        applyFill: fillId ? 1 : undefined,
        applyBorder: borderId ? 1 : undefined,
        applyAlignment: alignment ? 1 : undefined,
      },
      alignment,
    );
  });
  const dxfEls = dxfs.map((d) =>
    el(
      'dxf',
      {},
      d.font &&
        el(
          'font',
          {},
          d.font.bold && el('b'),
          d.font.italic && el('i'),
          d.font.strike && el('strike'),
          d.font.underline && el('u'),
          d.font.color && el('color', { rgb: argb(d.font.color) }),
        ),
      d.numFmt && el('numFmt', { numFmtId: numFmtId(d.numFmt), formatCode: d.numFmt }),
      d.fill && el('fill', {}, el('patternFill', {}, el('bgColor', { rgb: argb(d.fill) }))),
      d.border && borderXml(d.border),
    ),
  );
  return el(
    'styleSheet',
    { xmlns: NS.x },
    customFmts.length > 0 && el('numFmts', { count: customFmts.length }, customFmts),
    el('fonts', { count: fontEls.length }, fontEls),
    el('fills', { count: fillEls.length }, fillEls),
    el('borders', { count: borderEls.length }, borderEls),
    el('cellStyleXfs', { count: 1 }, el('xf', { numFmtId: 0, fontId: 0, fillId: 0, borderId: 0 })),
    el('cellXfs', { count: xfs.length }, xfs),
    el('cellStyles', { count: 1 }, el('cellStyle', { name: 'Normal', xfId: 0, builtinId: 0 })),
    el('dxfs', { count: dxfEls.length }, dxfEls),
    el('tableStyles', {
      count: 0,
      defaultTableStyle: 'TableStyleMedium2',
      defaultPivotStyle: 'PivotStyleLight16',
    }),
  );
}
