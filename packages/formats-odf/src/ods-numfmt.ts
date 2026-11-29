import {
  childElements,
  el,
  findChild,
  localName,
  textContent,
  type XmlElement,
} from '@workdeck/formats-ooxml';
import { attr, ODF } from './package';

const COLORS: Record<string, string> = {
  '#FF0000': 'Red',
  '#0000FF': 'Blue',
  '#00FF00': 'Green',
  '#000000': 'Black',
  '#FFFFFF': 'White',
  '#FFFF00': 'Yellow',
  '#FF00FF': 'Magenta',
  '#00FFFF': 'Cyan',
};

/** Literal text in a format code; separators like / - : and spaces need no quotes. */
const quote = (text: string) =>
  !text ? '' : /^[\s/\-:,()]+$/.test(text) ? text : `"${text.replace(/"/g, '')}"`;

function numberCode(n: XmlElement): string {
  const decimals = Number(attr(n, ODF.number, 'decimal-places') ?? 0);
  const minInt = Number(attr(n, ODF.number, 'min-integer-digits') ?? 1);
  const grouping = attr(n, ODF.number, 'grouping') === 'true';
  const zeros = '0'.repeat(minInt);
  const int = grouping ? `#,##${zeros || '0'}` : zeros || '#';
  return int + (decimals > 0 ? '.' + '0'.repeat(decimals) : '');
}

/** One data style (no maps) as a format code section. */
function sectionCode(style: XmlElement): string {
  const long = (n: XmlElement) => attr(n, ODF.number, 'style') === 'long';
  let out = '';
  const color = hexOf(findChild(style, ODF.style, 'text-properties'));
  if (color && COLORS[color]) out += `[${COLORS[color]}]`;
  for (const n of childElements(style)) {
    switch (localName(n.name)) {
      case 'number':
        out += numberCode(n);
        break;
      case 'scientific-number': {
        const decimals = Number(attr(n, ODF.number, 'decimal-places') ?? 2);
        const exp = Number(attr(n, ODF.number, 'min-exponent-digits') ?? 2);
        out += `0${decimals ? '.' + '0'.repeat(decimals) : ''}E+${'0'.repeat(exp)}`;
        break;
      }
      case 'fraction':
        out += `# ${'?'.repeat(Number(attr(n, ODF.number, 'min-numerator-digits') ?? 1))}/${'?'.repeat(Number(attr(n, ODF.number, 'min-denominator-digits') ?? 1))}`;
        break;
      case 'text': {
        const t = textContent(n);
        out += t === '%' ? '%' : quote(t);
        break;
      }
      case 'currency-symbol':
        out += quote(textContent(n));
        break;
      case 'text-content':
        out += '@';
        break;
      case 'day':
        out += long(n) ? 'dd' : 'd';
        break;
      case 'day-of-week':
        out += long(n) ? 'dddd' : 'ddd';
        break;
      case 'month':
        out +=
          attr(n, ODF.number, 'textual') === 'true'
            ? long(n)
              ? 'mmmm'
              : 'mmm'
            : long(n)
              ? 'mm'
              : 'm';
        break;
      case 'year':
        out += long(n) ? 'yyyy' : 'yy';
        break;
      case 'hours':
        out += long(n) ? 'hh' : 'h';
        break;
      case 'minutes':
        out += long(n) ? 'mm' : 'm';
        break;
      case 'seconds': {
        const decimals = Number(attr(n, ODF.number, 'decimal-places') ?? 0);
        out += (long(n) ? 'ss' : 's') + (decimals ? '.' + '0'.repeat(decimals) : '');
        break;
      }
      case 'am-pm':
        out += 'AM/PM';
        break;
    }
  }
  // Elapsed hours (`[h]:mm`) are a flag on the whole time style.
  if (attr(style, ODF.number, 'truncate-on-overflow') === 'false')
    out = out.replace(/^(\[\w+\])?(h+)/, '$1[$2]');
  return out;
}

function hexOf(props: XmlElement | undefined): string | undefined {
  const color = props && attr(props, ODF.fo, 'color');
  return color?.toUpperCase();
}

/**
 * An ODF data style as an Excel format code. Conditional maps (LibreOffice's way of giving
 * negatives their own look) become the leading sections; undefined for General.
 */
export function dataStyleCode(
  styles: Map<string, XmlElement>,
  name: string | undefined,
): string | undefined {
  const style = name ? styles.get(name) : undefined;
  if (!style) return undefined;
  const sections: string[] = [];
  for (const map of childElements(style)) {
    if (localName(map.name) !== 'map') continue;
    const target = styles.get(attr(map, ODF.style, 'apply-style-name') ?? '');
    if (target) sections.push(sectionCode(target));
  }
  // LibreOffice writes "-" as text in its negative section, which Excel's sections expect too.
  sections.push(sectionCode(style));
  const code = sections.join(';');
  return code && !/^General$/i.test(code) ? code : undefined;
}

// ---------------------------------------------------------------------------------------------
// Excel format code → ODF data style

type Token = { kind: 'lit'; text: string } | { kind: 'code'; code: string };

function tokenize(section: string): Token[] {
  const out: Token[] = [];
  for (let i = 0; i < section.length;) {
    const rest = section.slice(i);
    let m: RegExpExecArray | null;
    if (rest[0] === '"') {
      const end = section.indexOf('"', i + 1);
      const stop = end < 0 ? section.length : end;
      out.push({ kind: 'lit', text: section.slice(i + 1, stop) });
      i = stop + 1;
    } else if (rest[0] === '\\') {
      out.push({ kind: 'lit', text: rest[1] ?? '' });
      i += 2;
    } else if ((m = /^\[\$([^\]-]*)[^\]]*\]/.exec(rest))) {
      out.push({ kind: 'code', code: `$${m[1]}` });
      i += m[0].length;
    } else if ((m = /^\[(h+|m+|s+)\]/i.exec(rest))) {
      out.push({ kind: 'code', code: `[${m[1]!.toLowerCase()}]` });
      i += m[0].length;
    } else if (rest[0] === '[') {
      const end = section.indexOf(']', i);
      i = end < 0 ? section.length : end + 1;
    } else if ((m = /^(AM\/PM|A\/P)/i.exec(rest))) {
      out.push({ kind: 'code', code: 'AM/PM' });
      i += m[0].length;
    } else if ((m = /^(y+|m+|d+|h+|s+(?:\.0+)?)/i.exec(rest))) {
      out.push({ kind: 'code', code: m[1]!.toLowerCase() });
      i += m[0].length;
    } else if ((m = /^[#0?,.]+(?:E[+-]0+)?/i.exec(rest))) {
      out.push({ kind: 'code', code: m[0] });
      i += m[0].length;
    } else if (rest[0] === '_' || rest[0] === '*') {
      out.push({ kind: 'lit', text: rest[0] === '_' ? ' ' : '' });
      i += 2;
    } else {
      out.push(
        rest[0] === '%' || rest[0] === '@'
          ? { kind: 'code', code: rest[0] }
          : { kind: 'lit', text: rest[0]! },
      );
      i++;
    }
  }
  return out;
}

function numberEl(code: string): XmlElement {
  const [int = '', frac = ''] = code.replace(/E.*$/i, '').split('.');
  const decimals = frac.replace(/[^0#?]/g, '').length;
  const minDecimals = frac.replace(/[^0]/g, '').length;
  const exp = /E[+-](0+)/i.exec(code);
  if (exp) {
    return el('number:scientific-number', {
      'number:decimal-places': decimals,
      'number:min-integer-digits': 1,
      'number:min-exponent-digits': exp[1]!.length,
    });
  }
  return el('number:number', {
    'number:decimal-places': decimals,
    'number:min-decimal-places': minDecimals,
    'number:min-integer-digits': int.replace(/[^0]/g, '').length,
    'number:grouping': int.includes(',') ? 'true' : undefined,
  });
}

/**
 * An ODF data style for an Excel format code, named `name`; undefined for General.
 * shortcut: only the first (positive) section is written; negatives use its look with a minus.
 */
export function codeToDataStyle(code: string | undefined, name: string): XmlElement | undefined {
  if (!code || /^general$/i.test(code.trim())) return undefined;
  const section = code.split(';')[0]!;
  const tokens = tokenize(section);
  const codes = tokens.flatMap((t) => (t.kind === 'code' ? [t.code] : []));
  const lit = (t: Token) =>
    t.kind === 'lit' && t.text ? el('number:text', {}, t.text) : undefined;
  if (codes.includes('@')) {
    return el(
      'number:text-style',
      { 'style:name': name },
      tokens.map((t) => (t.kind === 'code' && t.code === '@' ? el('number:text-content') : lit(t))),
    );
  }
  const isDate =
    codes.some((c) => /^(y|d|h|s|\[|AM)/.test(c)) ||
    (codes.some((c) => c[0] === 'm') && !codes.some((c) => /[0#]/.test(c)));
  if (isDate) {
    const hasDate =
      codes.some((c) => /^[yd]/.test(c)) || codes.some((c) => c[0] === 'm' && c.length > 2);
    const elapsed = codes.some((c) => c.startsWith('['));
    const children = tokens.map((t, i) => {
      if (t.kind === 'lit') return lit(t);
      const c = t.code.replace(/^\[|\]$/g, '');
      const long = c.length >= 2 ? 'long' : undefined;
      const prev = codes[codes.indexOf(t.code) - 1] ?? '';
      const next = tokens.slice(i + 1).find((x) => x.kind === 'code') as
        { code: string } | undefined;
      switch (c[0]) {
        case 'y':
          return el('number:year', { 'number:style': c.length > 2 ? 'long' : undefined });
        case 'd':
          return c.length > 2
            ? el('number:day-of-week', { 'number:style': c.length > 3 ? 'long' : undefined })
            : el('number:day', { 'number:style': long });
        case 'h':
          return el('number:hours', { 'number:style': long });
        case 's': {
          const decimals = /\.(0+)/.exec(c)?.[1]?.length;
          return el('number:seconds', {
            'number:style': /^ss/.test(c) ? 'long' : undefined,
            'number:decimal-places': decimals,
          });
        }
        case 'm':
          if (
            c.length <= 2 &&
            (prev.startsWith('h') || prev.startsWith('[h') || next?.code.startsWith('s'))
          )
            return el('number:minutes', { 'number:style': long });
          return el('number:month', {
            'number:style': c.length === 2 || c.length >= 4 ? 'long' : undefined,
            'number:textual': c.length >= 3 ? 'true' : undefined,
          });
        case 'A':
          return el('number:am-pm');
        default:
          return undefined;
      }
    });
    return el(
      hasDate ? 'number:date-style' : 'number:time-style',
      { 'style:name': name, 'number:truncate-on-overflow': elapsed ? 'false' : undefined },
      children,
    );
  }
  if (/[?#0]\s*\/\s*[?#\d]/.test(section)) {
    return el(
      'number:number-style',
      { 'style:name': name },
      el('number:fraction', {
        'number:min-integer-digits': section.trimStart().startsWith('#') ? 0 : undefined,
        'number:min-numerator-digits': 1,
        'number:min-denominator-digits': (/\/(\?+)/.exec(section)?.[1] ?? '?').length,
      }),
    );
  }
  const percent = codes.includes('%');
  const currency = codes.find((c) => c.startsWith('$'));
  const children = tokens.map((t) => {
    if (t.kind === 'lit') {
      // A quoted currency symbol next to the number reads as the currency.
      return !currency && /^[$€£¥]$/.test(t.text)
        ? el('number:currency-symbol', {}, t.text)
        : lit(t);
    }
    if (t.code === '%') return el('number:text', {}, '%');
    if (t.code.startsWith('$')) return el('number:currency-symbol', {}, t.code.slice(1));
    if (/[0#?]/.test(t.code)) return numberEl(t.code);
    return undefined;
  });
  const hasCurrency = children.some((c) => c?.name === 'number:currency-symbol');
  return el(
    percent
      ? 'number:percentage-style'
      : hasCurrency
        ? 'number:currency-style'
        : 'number:number-style',
    { 'style:name': name },
    children,
  );
}
