import { formatGeneral } from './coerce';
import { DAY_NAMES, MONTH_NAMES, dayOfWeek, serialToDate } from './dates';

/** Splits a format code into its `;`-separated sections, respecting quotes and escapes. */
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
    } else {
      cur += ch;
    }
  }
  out.push(cur);
  return out;
}

/** Removes quoted text, escapes and bracketed codes such as colours. */
function stripLiterals(section: string): string {
  return section
    .replace(/"[^"]*"/g, '')
    .replace(/\\./g, '')
    .replace(/\[[^\]]*\]/g, '');
}

const CONDITION = /\[(<=|>=|<>|<|>|=)\s*(-?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?)\]/;
/** `[$€-407]`: a currency symbol with a locale; `[$-409]` is a locale alone. */
const CURRENCY = /^\[\$([^\]-]*)(?:-[0-9A-Fa-f]+)?\]/;
/** Windows system date/time formats, shown as the en-US long date and time. */
const SYSTEM_FORMATS: Record<string, string> = {
  F800: 'dddd, mmmm d, yyyy',
  F400: 'h:mm:ss AM/PM',
};

function meets(value: number, m: RegExpExecArray): boolean {
  const n = Number(m[2]);
  switch (m[1]) {
    case '<':
      return value < n;
    case '<=':
      return value <= n;
    case '>':
      return value > n;
    case '>=':
      return value >= n;
    case '=':
      return value === n;
    default:
      return value !== n;
  }
}

/**
 * The section of a format code that applies to a number, and whether a minus sign is added.
 * Sections are positive;negative;zero;text, or chosen by `[>=100]`-style conditions.
 */
export function pickSection(
  value: number,
  format: string,
): { section: string; autoMinus: boolean } {
  const sections = splitSections(format);
  const conds = sections.slice(0, 2).map((s) => CONDITION.exec(s));
  if (conds[0] || conds[1]) {
    for (let i = 0; i < conds.length; i++) {
      const m = conds[i];
      if (m ? meets(value, m) : i === 1) return { section: sections[i]!, autoMinus: true };
    }
    // shortcut: with no third section Excel fills the cell with #; we use the last section.
    return { section: sections[2] ?? sections.at(-1)!, autoMinus: true };
  }
  if (value < 0 && sections.length >= 2 && sections[1] !== '')
    return { section: sections[1]!, autoMinus: false };
  if (value === 0 && sections.length >= 3) return { section: sections[2]!, autoMinus: true };
  return { section: sections[0]!, autoMinus: true };
}

function isDateFormat(section: string): boolean {
  return /[ymdhs]|AM\/PM|A\/P/i.test(stripLiterals(section));
}

function roundHalfAway(n: number, digits: number): number {
  const f = 10 ** digits;
  const v = Number((Math.abs(n) * f).toPrecision(15));
  return (Math.sign(n) * Math.round(v)) / f;
}

type DateToken = { kind: 'lit'; text: string } | { kind: 'code'; code: string };

function tokenizeDate(section: string): DateToken[] {
  const tokens: DateToken[] = [];
  let i = 0;
  while (i < section.length) {
    const rest = section.slice(i);
    const ch = section[i]!;
    let m: RegExpExecArray | null;
    if (ch === '"') {
      const end = section.indexOf('"', i + 1);
      const stop = end < 0 ? section.length : end;
      tokens.push({ kind: 'lit', text: section.slice(i + 1, stop) });
      i = stop + 1;
    } else if (ch === '\\') {
      tokens.push({ kind: 'lit', text: section[i + 1] ?? '' });
      i += 2;
    } else if ((m = /^\[(h+|m+|s+)\]/i.exec(rest))) {
      tokens.push({ kind: 'code', code: `[${m[1]!.toLowerCase()}]` });
      i += m[0].length;
    } else if (ch === '[') {
      const end = section.indexOf(']', i);
      i = end < 0 ? section.length : end + 1;
    } else if ((m = /^(AM\/PM|A\/P)/i.exec(rest))) {
      tokens.push({ kind: 'code', code: m[1]!.toUpperCase() });
      i += m[0].length;
    } else if ((m = /^(y+|m+|d+|h+|s+)/i.exec(rest))) {
      tokens.push({ kind: 'code', code: m[1]!.toLowerCase() });
      i += m[0].length;
    } else if ((m = /^\.0+/.exec(rest)) && tokens.at(-1)?.kind === 'code') {
      tokens.push({ kind: 'code', code: m[0] });
      i += m[0].length;
    } else if (ch === '_' || ch === '*') {
      if (ch === '_') tokens.push({ kind: 'lit', text: ' ' });
      i += 2;
    } else {
      tokens.push({ kind: 'lit', text: ch });
      i++;
    }
  }
  return tokens;
}

function formatDate(serial: number, section: string): string {
  const tokens = tokenizeDate(section);
  const codes = tokens.filter((t): t is { kind: 'code'; code: string } => t.kind === 'code');
  const ampm = codes.some((t) => t.code === 'AM/PM' || t.code === 'A/P');
  const fracDigits = Math.max(
    0,
    ...codes.map((t) => (t.code.startsWith('.') ? t.code.length - 1 : 0)),
  );
  const scale = 10 ** fracDigits;
  const totalUnits = Math.round(serial * 86400 * scale);
  const days = Math.floor(totalUnits / (86400 * scale));
  const dayUnits = totalUnits - days * 86400 * scale;
  const secsWhole = Math.floor(dayUnits / scale);
  const frac = dayUnits - secsWhole * scale;
  const hour = Math.floor(secsWhole / 3600);
  const minute = Math.floor(secsWhole / 60) % 60;
  const second = secsWhole % 60;
  const { year, month, day } = serialToDate(days);
  const pad = (n: number, w: number) => String(n).padStart(w, '0');

  let out = '';
  for (let i = 0; i < tokens.length; i++) {
    const t = tokens[i]!;
    if (t.kind === 'lit') {
      out += t.text;
      continue;
    }
    const c = t.code;
    if (c[0] === 'm' && c.length <= 2) {
      const prev = codes[codes.indexOf(t) - 1]?.code ?? '';
      const next = codes[codes.indexOf(t) + 1]?.code ?? '';
      if (prev[0] === 'h' || prev.startsWith('[h') || next[0] === 's') {
        out += pad(minute, c.length);
        continue;
      }
    }
    switch (c[0]) {
      case 'y':
        out += c.length <= 2 ? pad(year % 100, 2) : pad(year, 4);
        break;
      case 'm':
        if (c.length === 1) out += month;
        else if (c.length === 2) out += pad(month, 2);
        else if (c.length === 3) out += MONTH_NAMES[month - 1]!.slice(0, 3);
        else if (c.length === 5) out += MONTH_NAMES[month - 1]![0];
        else out += MONTH_NAMES[month - 1];
        break;
      case 'd':
        if (c.length <= 2) out += pad(day, c.length);
        else if (c.length === 3) out += DAY_NAMES[dayOfWeek(days)]!.slice(0, 3);
        else out += DAY_NAMES[dayOfWeek(days)];
        break;
      case 'h': {
        const h = ampm ? hour % 12 || 12 : hour;
        out += pad(h, Math.min(c.length, 2));
        break;
      }
      case 's':
        out += pad(second, Math.min(c.length, 2));
        break;
      case '.':
        out += '.' + pad(frac, fracDigits).slice(0, c.length - 1);
        break;
      case '[': {
        const unit = c[1];
        const total = days * 86400 + secsWhole;
        const v =
          unit === 'h' ? Math.floor(total / 3600) : unit === 'm' ? Math.floor(total / 60) : total;
        out += pad(v, c.length - 2);
        break;
      }
      case 'A':
        out += c === 'AM/PM' ? (hour < 12 ? 'AM' : 'PM') : hour < 12 ? 'A' : 'P';
        break;
    }
  }
  return out;
}

function formatNumberSection(value: number, section: string, autoMinus: boolean): string {
  // Split the section into literal text and the numeric picture.
  type Tok = { lit: string } | { ph: string };
  const toks: Tok[] = [];
  for (let i = 0; i < section.length; i++) {
    const ch = section[i]!;
    if (ch === '"') {
      const end = section.indexOf('"', i + 1);
      const stop = end < 0 ? section.length : end;
      toks.push({ lit: section.slice(i + 1, stop) });
      i = stop;
    } else if (ch === '\\') {
      toks.push({ lit: section[i + 1] ?? '' });
      i++;
    } else if (ch === '[') {
      const currency = CURRENCY.exec(section.slice(i));
      if (currency?.[1]) toks.push({ lit: currency[1] });
      const end = section.indexOf(']', i);
      i = end < 0 ? section.length : end;
    } else if (ch === '_') {
      toks.push({ lit: ' ' });
      i++;
    } else if (ch === '*') {
      i++;
    } else if ('0#?.,%'.includes(ch)) {
      toks.push({ ph: ch });
    } else if ((ch === 'E' || ch === 'e') && /[+-]/.test(section[i + 1] ?? '')) {
      toks.push({ ph: 'E' + section[i + 1] });
      i++;
    } else {
      toks.push({ lit: ch });
    }
  }

  const phs = toks.flatMap((t) => ('ph' in t ? [t.ph] : []));
  const percents = phs.filter((p) => p === '%').length;
  let v = Math.abs(value) * 100 ** percents;
  const expIdx = phs.findIndex((p) => p[0] === 'E');
  const mantissa = expIdx >= 0 ? phs.slice(0, expIdx) : phs;
  const expDigits = expIdx >= 0 ? phs.slice(expIdx + 1).filter((p) => '0#?'.includes(p)).length : 0;
  const dot = mantissa.indexOf('.');
  const intPh = (dot >= 0 ? mantissa.slice(0, dot) : mantissa).filter((p) => p !== '%');
  const fracPh = dot >= 0 ? mantissa.slice(dot + 1).filter((p) => '0#?'.includes(p)) : [];
  const intDigits = intPh.filter((p) => '0#?'.includes(p));

  // Trailing commas scale by 1000; commas between digits mean grouping.
  let lastDigit = -1;
  intPh.forEach((p, i) => {
    if ('0#?'.includes(p)) lastDigit = i;
  });
  const trailingCommas = intPh.slice(lastDigit + 1).filter((p) => p === ',').length;
  const grouping = intPh.slice(0, lastDigit).includes(',');
  v /= 1000 ** trailingCommas;

  let exponent = 0;
  if (expIdx >= 0 && v !== 0) {
    const step = Math.max(1, intDigits.length);
    exponent = Math.floor(Math.log10(v));
    exponent = intDigits.length > 1 ? Math.floor(exponent / step) * step : exponent;
    v /= 10 ** exponent;
    if (roundHalfAway(v, fracPh.length) >= 10 ** Math.max(1, intDigits.length)) {
      v /= 10;
      exponent += 1;
    }
  }

  const rounded = roundHalfAway(v, fracPh.length);
  const [intRaw, fracRaw = ''] = rounded.toFixed(fracPh.length).split('.') as [string, string?];
  let intStr = intRaw === '0' && !intDigits.includes('0') ? '' : intRaw;
  const minInt = intDigits.filter((p) => p === '0').length;
  intStr = intStr.padStart(minInt, '0');
  const spaceInt = intDigits.filter((p) => p === '?').length;
  if (grouping) intStr = intStr.replace(/\B(?=(\d{3})+(?!\d))/g, ',');
  if (intStr.length < minInt + spaceInt) intStr = intStr.padStart(minInt + spaceInt, ' ');

  let fracStr = fracRaw;
  let minFrac = 0;
  fracPh.forEach((p, i) => {
    if (p !== '#') minFrac = i + 1;
  });
  while (fracStr.length > minFrac && fracStr.endsWith('0')) fracStr = fracStr.slice(0, -1);
  fracStr = fracStr
    .padEnd(minFrac, '0')
    .split('')
    .map((c, i) =>
      fracPh[i] === '?' && c === '0' && i >= fracStr.replace(/0+$/, '').length ? ' ' : c,
    )
    .join('');

  const expStr =
    expIdx >= 0
      ? 'E' +
        (exponent < 0 ? '-' : phs[expIdx] === 'E+' ? '+' : '') +
        String(Math.abs(exponent)).padStart(expDigits, '0')
      : '';

  let out = '';
  let seenInt = false;
  let seenDot = false;
  let seenExp = false;
  for (const t of toks) {
    if ('lit' in t) {
      out += t.lit;
      continue;
    }
    const p = t.ph;
    if (p === '%') out += '%';
    else if (p[0] === 'E') {
      out += expStr;
      seenExp = true;
    } else if (seenExp) continue;
    else if (p === '.') {
      if (!seenInt) {
        out += intStr;
        seenInt = true;
      }
      out += '.';
      seenDot = true;
      out += fracStr;
    } else if (!seenDot && !seenInt && '0#?'.includes(p)) {
      out += intStr;
      seenInt = true;
    }
  }
  const negative = value < 0 && rounded !== 0;
  return (autoMinus && negative ? '-' : '') + out;
}

/**
 * Formats a number with an Excel number format code. Supports General, digit placeholders
 * (`0 # ?`), grouping, scaling commas, percent, scientific, literals, up to four sections,
 * and date/time codes.
 */
export function formatNumber(value: number, format: string): string {
  const picked = pickSection(value, format);
  const { autoMinus } = picked;
  const system = /\[\$-(F800|F400)\]/i.exec(picked.section);
  const section = system ? SYSTEM_FORMATS[system[1]!.toUpperCase()]! : picked.section;
  if (/^\s*general\s*$/i.test(stripLiterals(section)) || section.trim() === '') {
    const g = formatGeneral(Math.abs(value));
    return (value < 0 && autoMinus ? '-' : '') + section.replace(/general/i, g);
  }
  if (isDateFormat(section)) {
    if (value < 0) return '#'.repeat(10);
    return formatDate(value, section);
  }
  return formatNumberSection(value, section, autoMinus);
}

/** Formats text with a format code: uses the fourth section (with `@`) if present. */
export function formatText(text: string, format: string): string {
  const sections = splitSections(format);
  const section = sections.length >= 4 ? sections[3]! : sections.find((s) => s.includes('@'));
  if (section === undefined) return text;
  let out = '';
  for (let i = 0; i < section.length; i++) {
    const ch = section[i]!;
    if (ch === '"') {
      const end = section.indexOf('"', i + 1);
      const stop = end < 0 ? section.length : end;
      out += section.slice(i + 1, stop);
      i = stop;
    } else if (ch === '\\') {
      out += section[++i] ?? '';
    } else if (ch === '@') {
      out += text;
    } else {
      out += ch;
    }
  }
  return out;
}
