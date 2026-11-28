/**
 * Line break opportunities: a pragmatic subset of UAX #14 (Unicode Line
 * Breaking Algorithm), dependency free. Covers spaces, mandatory breaks,
 * hyphens and dashes, opening/closing punctuation, quotes, no-break glue,
 * zero-width space, combining marks and CJK ideographs/kana/hangul.
 * Not covered: the full pair table, numeric prefix/postfix rules, Hebrew,
 * South-East Asian dictionary breaking, emoji modifier sequences.
 */

export const NO_BREAK = 0;
export const BREAK_ALLOWED = 1;
export const BREAK_MANDATORY = 2;
export type BreakKind = typeof NO_BREAK | typeof BREAK_ALLOWED | typeof BREAK_MANDATORY;

/** Simplified UAX #14 line breaking classes. */
export enum LineClass {
  AL, // alphabetic and everything not listed
  NU, // digits
  SP, // space
  BK, // mandatory break (LF, LS, PS, VT, FF)
  CR, // carriage return
  GL, // non-breaking glue (NBSP, NNBSP, figure space, WJ, ZWNBSP)
  ZW, // zero-width space
  ZWJ, // zero-width joiner
  CM, // combining mark
  BA, // break after (tab, hyphen U+2010, en dash, soft hyphen, ...)
  HY, // hyphen-minus
  B2, // em dash (break before and after)
  OP, // opening punctuation
  CL, // closing punctuation (incl. CP)
  EX, // exclamation / interrogation
  IS, // infix separators , . : ;
  NS, // non-starters (small kana, prolonged sound mark, ...)
  QU, // quotation marks
  ID, // ideographic
  CB, // contingent break (object replacement: images)
}

const OPENERS = new Set(
  '([{\u00ab\u2018\u201c\u3008\u300a\u300c\u300e\u3010\u3014\u3016\u3018\uff08\uff3b\uff5b'.split(
    '',
  ),
);
const CLOSERS = new Set(
  ')]}\u00bb\u2019\u201d\u3001\u3002\u3009\u300b\u300d\u300f\u3011\u3015\u3017\u3019\uff09\uff0c\uff0e\uff3d\uff5d'.split(
    '',
  ),
);
const NON_STARTERS = new Set(
  '\u3005\u303b\u309d\u309e\u30fb\u30fc\u30fd\u30fe\u3041\u3043\u3045\u3047\u3049\u3063\u3083\u3085\u3087\u308e\u30a1\u30a3\u30a5\u30a7\u30a9\u30c3\u30e3\u30e5\u30e7\u30ee\u30f5\u30f6'.split(
    '',
  ),
);

export function lineClass(cp: number): LineClass {
  if (cp < 0x80) {
    if (cp >= 0x30 && cp <= 0x39) return LineClass.NU;
    if ((cp >= 0x41 && cp <= 0x5a) || (cp >= 0x61 && cp <= 0x7a)) return LineClass.AL;
    switch (cp) {
      case 0x20:
        return LineClass.SP;
      case 0x0a:
      case 0x0b:
      case 0x0c:
        return LineClass.BK;
      case 0x0d:
        return LineClass.CR;
      case 0x09:
        return LineClass.BA;
      case 0x2d:
        return LineClass.HY;
      case 0x21:
      case 0x3f:
        return LineClass.EX;
      case 0x2c:
      case 0x2e:
      case 0x3a:
      case 0x3b:
        return LineClass.IS;
      case 0x22:
      case 0x27:
        return LineClass.QU;
    }
    const ch = String.fromCharCode(cp);
    if (OPENERS.has(ch)) return LineClass.OP;
    if (CLOSERS.has(ch)) return LineClass.CL;
    return LineClass.AL;
  }
  switch (cp) {
    case 0x85:
    case 0x2028:
    case 0x2029:
      return LineClass.BK;
    case 0xa0:
    case 0x202f:
    case 0x2007:
    case 0x2060:
    case 0xfeff:
    case 0x2011:
      return LineClass.GL;
    case 0x200b:
      return LineClass.ZW;
    case 0x200d:
      return LineClass.ZWJ;
    case 0xad:
    case 0x2010:
    case 0x2012:
    case 0x2013:
    case 0x2000:
    case 0x2001:
    case 0x2002:
    case 0x2003:
    case 0x2004:
    case 0x2005:
    case 0x2006:
    case 0x2008:
    case 0x2009:
    case 0x200a:
    case 0x3000:
      return LineClass.BA;
    case 0x2014:
      return LineClass.B2;
    case 0xfffc:
      return LineClass.CB;
    case 0x2018:
    case 0x2019:
    case 0x201c:
    case 0x201d:
      // Treated as quotes (no break around) rather than OP/CL in Latin text.
      return LineClass.QU;
    case 0x203c:
    case 0x2049:
    case 0xff01:
    case 0xff1f:
      return LineClass.EX;
    case 0xff1a:
    case 0xff1b:
      return LineClass.NS;
  }
  const ch = String.fromCodePoint(cp);
  if (OPENERS.has(ch)) return LineClass.OP;
  if (CLOSERS.has(ch)) return LineClass.CL;
  if (NON_STARTERS.has(ch)) return LineClass.NS;
  if (
    (cp >= 0x0300 && cp <= 0x036f) ||
    (cp >= 0x1ab0 && cp <= 0x1aff) ||
    (cp >= 0x1dc0 && cp <= 0x1dff) ||
    (cp >= 0x20d0 && cp <= 0x20ff) ||
    (cp >= 0xfe00 && cp <= 0xfe0f) ||
    (cp >= 0xfe20 && cp <= 0xfe2f)
  ) {
    return LineClass.CM;
  }
  if (
    (cp >= 0x2e80 && cp <= 0x2fff) || // CJK radicals, Kangxi
    (cp >= 0x3040 && cp <= 0x30ff) || // Hiragana, Katakana
    (cp >= 0x3100 && cp <= 0x31ff) || // Bopomofo, Katakana ext.
    (cp >= 0x3200 && cp <= 0x4dbf) || // enclosed CJK, CJK ext. A
    (cp >= 0x4e00 && cp <= 0x9fff) || // CJK unified ideographs
    (cp >= 0xa000 && cp <= 0xa4cf) || // Yi
    (cp >= 0xac00 && cp <= 0xd7a3) || // Hangul syllables
    (cp >= 0xf900 && cp <= 0xfaff) || // CJK compatibility ideographs
    (cp >= 0xff01 && cp <= 0xff60) || // fullwidth forms
    (cp >= 0x1f300 && cp <= 0x1faff) || // emoji pictographs
    (cp >= 0x20000 && cp <= 0x3fffd) // CJK ext. B+
  ) {
    return LineClass.ID;
  }
  return LineClass.AL;
}

/**
 * Computes break opportunities for `text`. The result has `text.length + 1`
 * entries; entry `i` describes a break *before* code unit `i`. Entries inside
 * a surrogate pair are always NO_BREAK. Entry 0 and the final entry are
 * NO_BREAK (the end of text is not a break opportunity in itself).
 */
export function findBreakOpportunities(text: string): Uint8Array {
  const n = text.length;
  const out = new Uint8Array(n + 1);
  if (n === 0) return out;

  // Classes per code unit start (low surrogates get the class of their pair).
  const classes = new Uint8Array(n);
  for (let i = 0; i < n; i++) {
    const cp = text.codePointAt(i)!;
    const cls = lineClass(cp);
    classes[i] = cls;
    if (cp > 0xffff) classes[++i] = cls;
  }

  let beforeSpaces: LineClass = classes[0]! as LineClass; // last non-space class
  for (let i = 1; i < n; i++) {
    const prev = classes[i - 1]! as LineClass;
    const cur = classes[i]! as LineClass;
    if (prev !== LineClass.SP) beforeSpaces = prev;
    const code = text.charCodeAt(i);
    if (code >= 0xdc00 && code <= 0xdfff) continue; // inside a surrogate pair
    out[i] = pairBreak(prev, cur, beforeSpaces, i >= 2 ? (classes[i - 2]! as LineClass) : null);
  }
  return out;
}

function pairBreak(
  prev: LineClass,
  cur: LineClass,
  beforeSpaces: LineClass,
  prevPrev: LineClass | null,
): BreakKind {
  // LB4/LB5: always break after hard breaks (CR LF stays together).
  if (prev === LineClass.CR) return cur === LineClass.BK ? NO_BREAK : BREAK_MANDATORY;
  if (prev === LineClass.BK) return BREAK_MANDATORY;
  // LB6/LB7: never break before hard breaks, spaces or ZW.
  if (cur === LineClass.BK || cur === LineClass.CR) return NO_BREAK;
  if (cur === LineClass.SP || cur === LineClass.ZW) return NO_BREAK;
  // LB8: break after ZW.
  if (prev === LineClass.ZW) return BREAK_ALLOWED;
  // LB8a/LB9: never break after ZWJ or before combining marks.
  if (prev === LineClass.ZWJ || cur === LineClass.CM || cur === LineClass.ZWJ) return NO_BREAK;
  // LB11/LB12: glue.
  if (prev === LineClass.GL || cur === LineClass.GL) return NO_BREAK;
  // LB13: no break before closing punctuation, exclamation, infix separators.
  if (cur === LineClass.CL || cur === LineClass.EX || cur === LineClass.IS) return NO_BREAK;
  // LB14: no break after opening punctuation, even across spaces.
  if (beforeSpaces === LineClass.OP) return NO_BREAK;
  // LB18: break after spaces.
  if (prev === LineClass.SP) return BREAK_ALLOWED;
  // LB19: no break around quotation marks.
  if (prev === LineClass.QU || cur === LineClass.QU) return NO_BREAK;
  // LB20: contingent break objects break on both sides.
  if (prev === LineClass.CB || cur === LineClass.CB) return BREAK_ALLOWED;
  // LB21: no break before hyphens, break-after marks and non-starters.
  if (cur === LineClass.BA || cur === LineClass.HY || cur === LineClass.NS) return NO_BREAK;
  // LB17/LB21: em dashes break on both sides except between each other.
  if (prev === LineClass.B2 || cur === LineClass.B2) {
    return prev === cur ? NO_BREAK : BREAK_ALLOWED;
  }
  // Break after hyphens/dashes, but not "-5" (LB25) and not a hyphen that
  // follows a space ("a -b" keeps "-b" together).
  if (prev === LineClass.HY || prev === LineClass.BA) {
    if (prev === LineClass.HY && cur === LineClass.NU) return NO_BREAK;
    if (prevPrev === null || prevPrev === LineClass.SP) return NO_BREAK;
    return BREAK_ALLOWED;
  }
  // LB30-ish: no break between opening punctuation and what follows handled
  // above; ideographs break on both sides (LB31 default).
  if (prev === LineClass.ID || cur === LineClass.ID) {
    if (prev === LineClass.OP) return NO_BREAK;
    return BREAK_ALLOWED;
  }
  return NO_BREAK;
}
