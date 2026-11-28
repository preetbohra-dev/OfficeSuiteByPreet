import { BREAK_ALLOWED, BREAK_MANDATORY, NO_BREAK, findBreakOpportunities } from './linebreak';
import type { BreakKind } from './linebreak';
import { resolveFont } from './measure';
import type { FontSpec, TextMeasurer } from './measure';
import { resolveParagraphStyle } from './model';
import type { FieldInline, LineSpacing, Paragraph, ParagraphStyle } from './model';
import { EPSILON } from './units';

export type PieceKind = 'text' | 'space' | 'tab' | 'image' | 'field' | 'break';

/**
 * The atomic unit the line breaker works with: a stretch of one font and one
 * kind between two cut points. Spaces are separate pieces so they can hang at
 * line ends and stretch under justification.
 */
export interface Piece {
  kind: PieceKind;
  text: string;
  font: FontSpec;
  start: number;
  end: number;
  width: number;
  ascent: number;
  descent: number;
  /** Whether a line may (or must) end after this piece. */
  breakAfter: BreakKind;
  imageId?: string;
  field?: FieldInline['field'];
}

/** A piece placed on a line; `x` is relative to the column's left edge. */
export interface PlacedPiece extends Piece {
  x: number;
}

export interface LineConstraints {
  /** Left edge of line `index` (indents applied). */
  start(index: number): number;
  /** Right edge every line must fit within. */
  right: number;
  /** Width of a tab beginning at `x` on line `index`. */
  tabWidth(x: number, index: number): number;
}

/**
 * Turns a paragraph's pieces into lines. Greedy first-fit is the default;
 * a Knuth-Plass implementation can be dropped in behind this interface.
 */
export interface LineBreaker {
  breakLines(
    pieces: Piece[],
    constraints: LineConstraints,
    measurer: TextMeasurer,
  ): PlacedPiece[][];
}

export type GlyphRunKind = 'text' | 'tab' | 'image' | 'field';

/** A run of glyphs in one font. Coordinates are relative to the column on a LineLayout. */
export interface GlyphRun {
  kind: GlyphRunKind;
  text: string;
  font: FontSpec;
  x: number;
  width: number;
  /** Paragraph text offsets covered by this run. */
  start: number;
  end: number;
  /** Extra advance added to every U+0020 in `text` (justification). */
  wordSpacing: number;
  imageId?: string;
  /** Box height of an image run (it sits on the baseline). */
  height?: number;
  field?: FieldInline['field'];
}

export interface LineLayout {
  /** Paragraph offsets [start, end) covered, including trailing spaces and break chars. */
  start: number;
  end: number;
  /** Left edge and width of the line's box (indents applied), relative to the column. */
  x: number;
  width: number;
  /** Where the content starts after alignment; the caret position on an empty line. */
  textX: number;
  contentWidth: number;
  ascent: number;
  descent: number;
  /** Line box height after line spacing. */
  height: number;
  /** Baseline offset from the top of the line box. */
  baseline: number;
  runs: GlyphRun[];
  /** Last line of the paragraph. */
  last: boolean;
}

export interface ParagraphLayout {
  style: ParagraphStyle;
  lines: LineLayout[];
  /** Total paragraph length in offset units. */
  length: number;
}

export interface ParagraphEnv {
  measurer: TextMeasurer;
  breaker: LineBreaker;
  baseFont: Partial<FontSpec> | undefined;
  defaultTabStop: number;
  /** Resolves field values (headers/footers). Without it fields use a placeholder. */
  fieldValue?: (field: FieldInline['field']) => string;
}

const BREAK_CHARS = '\n\r\u000b\u000c\u0085\u2028\u2029';
export const FIELD_PLACEHOLDER = '00';

/** Splits a paragraph into measured pieces at break opportunities and style changes. */
export function preparePieces(para: Paragraph, env: ParagraphEnv): Piece[] {
  const paraFont = resolveFont(env.baseFont, para.font);
  let full = '';
  for (const inline of para.content) {
    full += inline.type === 'text' ? inline.text : inline.type === 'image' ? '\ufffc' : '0';
  }
  const opps = findBreakOpportunities(full);
  const after = (i: number): BreakKind => (i < full.length ? (opps[i] as BreakKind) : NO_BREAK);
  const pieces: Piece[] = [];
  const { measurer } = env;
  let offset = 0;
  for (const inline of para.content) {
    if (inline.type === 'image') {
      pieces.push({
        kind: 'image',
        text: '\ufffc',
        font: paraFont,
        start: offset,
        end: offset + 1,
        width: inline.width,
        ascent: inline.height,
        descent: 0,
        breakAfter: after(offset + 1),
        ...(inline.id === undefined ? {} : { imageId: inline.id }),
      });
      offset++;
      continue;
    }
    if (inline.type === 'field') {
      const font = inline.font ? resolveFont(env.baseFont, para.font, inline.font) : paraFont;
      const value = env.fieldValue?.(inline.field) ?? FIELD_PLACEHOLDER;
      const m = measurer.measure(value, font);
      pieces.push({
        kind: 'field',
        text: value,
        font,
        start: offset,
        end: offset + 1,
        width: m.width,
        ascent: m.ascent,
        descent: m.descent,
        breakAfter: after(offset + 1),
        field: inline.field,
      });
      offset++;
      continue;
    }
    const font = inline.font ? resolveFont(env.baseFont, para.font, inline.font) : paraFont;
    const end = offset + inline.text.length;
    let i = offset;
    while (i < end) {
      const ch = full[i]!;
      if (BREAK_CHARS.includes(ch)) {
        const len = ch === '\r' && full[i + 1] === '\n' && i + 1 < end ? 2 : 1;
        const m = measurer.measure('', font);
        pieces.push({
          kind: 'break',
          text: full.slice(i, i + len),
          font,
          start: i,
          end: i + len,
          width: 0,
          ascent: m.ascent,
          descent: m.descent,
          breakAfter: BREAK_MANDATORY,
        });
        i += len;
        continue;
      }
      if (ch === '\t') {
        const m = measurer.measure('', font);
        pieces.push({
          kind: 'tab',
          text: '\t',
          font,
          start: i,
          end: i + 1,
          width: 0,
          ascent: m.ascent,
          descent: m.descent,
          breakAfter: after(i + 1),
        });
        i++;
        continue;
      }
      const isSpace = ch === ' ';
      let j = i + 1;
      while (j < end && opps[j] === NO_BREAK) {
        const c = full[j]!;
        if (c === '\t' || BREAK_CHARS.includes(c) || (c === ' ') !== isSpace) break;
        j++;
      }
      const t = full.slice(i, j);
      const m = measurer.measure(t, font);
      pieces.push({
        kind: isSpace ? 'space' : 'text',
        text: t,
        font,
        start: i,
        end: j,
        width: m.width,
        ascent: m.ascent,
        descent: m.descent,
        breakAfter: after(j),
      });
      i = j;
    }
    offset = end;
  }
  return pieces;
}

const isContent = (p: Piece): boolean => p.kind !== 'space' && p.kind !== 'break';

function slicePiece(p: Piece, from: number, to: number, measurer: TextMeasurer): Piece {
  const text = p.text.slice(from, to);
  const m = measurer.measure(text, p.font);
  return {
    ...p,
    text,
    start: p.start + from,
    end: p.start + to,
    width: m.width,
    breakAfter: to === p.text.length ? p.breakAfter : BREAK_ALLOWED,
  };
}

/** Largest prefix length (in code units, not splitting surrogates) that fits `avail`. */
function fittingPrefix(p: Piece, avail: number, measurer: TextMeasurer): number {
  let lo = 0;
  let hi = p.text.length;
  while (lo < hi) {
    const mid = (lo + hi + 1) >> 1;
    if (measurer.measure(p.text.slice(0, mid), p.font).width <= avail + EPSILON) lo = mid;
    else hi = mid - 1;
  }
  const code = p.text.charCodeAt(lo);
  if (lo > 0 && code >= 0xdc00 && code <= 0xdfff) lo--;
  return lo;
}

function firstCharLength(text: string): number {
  const cp = text.codePointAt(0) ?? 0;
  return cp > 0xffff ? 2 : 1;
}

/** Greedy first-fit: put as many break-delimited segments on a line as fit. */
export const greedyLineBreaker: LineBreaker = {
  breakLines(pieces, c, measurer) {
    const lines: PlacedPiece[][] = [];
    let line: PlacedPiece[] = [];
    let x = c.start(0);
    let lineHasContent = false;
    const newLine = (): void => {
      lines.push(line);
      line = [];
      lineHasContent = false;
      x = c.start(lines.length);
    };
    const place = (p: Piece, width: number): void => {
      line.push({ ...p, x, width });
      x += width;
      if (isContent(p)) lineHasContent = true;
    };

    let i = 0;
    while (i < pieces.length) {
      let j = i;
      while (j < pieces.length - 1 && pieces[j]!.breakAfter === NO_BREAK) j++;

      // Try the whole segment [i, j] on the current line.
      let tx = x;
      let contentEnd = -Infinity;
      const widths: number[] = [];
      for (let k = i; k <= j; k++) {
        const p = pieces[k]!;
        const w = p.kind === 'tab' ? c.tabWidth(tx, lines.length) : p.width;
        widths.push(w);
        tx += w;
        if (isContent(p)) contentEnd = tx;
      }
      if (contentEnd <= c.right + EPSILON) {
        for (let k = i; k <= j; k++) place(pieces[k]!, widths[k - i]!);
      } else if (lineHasContent) {
        newLine();
        continue; // retry the segment on a fresh line
      } else {
        // The segment alone is wider than the line: break it by character.
        for (let k = i; k <= j; k++) {
          let p = pieces[k]!;
          for (;;) {
            const w = p.kind === 'tab' ? c.tabWidth(x, lines.length) : p.width;
            if (!isContent(p) || x + w <= c.right + EPSILON) {
              place(p, w);
              break;
            }
            if (p.kind !== 'text') {
              if (lineHasContent) {
                newLine();
                continue;
              }
              place(p, w);
              break;
            }
            let m = fittingPrefix(p, c.right - x, measurer);
            if (m === 0 && !lineHasContent) m = firstCharLength(p.text);
            if (m === 0) {
              newLine();
              continue;
            }
            if (m >= p.text.length) {
              place(p, w);
              break;
            }
            const head = slicePiece(p, 0, m, measurer);
            place(head, head.width);
            newLine();
            p = slicePiece(p, m, p.text.length, measurer);
          }
        }
      }
      if (pieces[j]!.breakAfter === BREAK_MANDATORY) newLine();
      i = j + 1;
    }
    lines.push(line);
    return lines;
  },
};

export function lineConstraints(
  style: ParagraphStyle,
  width: number,
  defaultTabStop: number,
): LineConstraints {
  const firstStart = style.indentLeft + style.firstLine - style.hanging;
  const stops = style.tabStops.length ? [...style.tabStops].sort((a, b) => a - b) : style.tabStops;
  return {
    start: (index) => (index === 0 ? firstStart : style.indentLeft),
    right: width - style.indentRight,
    tabWidth(x, index) {
      let next = Infinity;
      for (const s of stops) {
        if (s > x + EPSILON) {
          next = s;
          break;
        }
      }
      if (index === 0 && style.hanging > 0 && style.indentLeft > x + EPSILON) {
        next = Math.min(next, style.indentLeft);
      }
      if (next === Infinity) {
        const interval = defaultTabStop > 0 ? defaultTabStop : 36;
        next = (Math.floor(x / interval + EPSILON) + 1) * interval;
      }
      return next - x;
    },
  };
}

export function applyLineSpacing(
  spacing: LineSpacing,
  ascent: number,
  descent: number,
): { height: number; baseline: number } {
  const natural = ascent + descent;
  let height: number;
  if (spacing.rule === 'multiple') height = natural * spacing.value;
  else if (spacing.rule === 'exact') height = spacing.value;
  else height = Math.max(natural, spacing.value);
  // Word places extra leading above the text: the descent sits on the line bottom.
  return { height, baseline: height - descent };
}

const sameFont = (a: FontSpec, b: FontSpec): boolean =>
  a === b ||
  (a.family === b.family && a.size === b.size && a.bold === b.bold && a.italic === b.italic);

function finishLine(
  placed: PlacedPiece[],
  index: number,
  last: boolean,
  lineStart: number,
  style: ParagraphStyle,
  c: LineConstraints,
  markMetrics: { ascent: number; descent: number },
): LineLayout {
  const start = c.start(index);
  const avail = c.right - start;
  let contentEnd = start;
  let lastTab = -1;
  let lastContent = -1;
  let ascent = 0;
  let descent = 0;
  for (let k = 0; k < placed.length; k++) {
    const p = placed[k]!;
    if (isContent(p)) {
      contentEnd = p.x + p.width;
      lastContent = k;
    }
    if (p.kind === 'tab') lastTab = k;
    if (p.ascent > ascent) ascent = p.ascent;
    if (p.descent > descent) descent = p.descent;
  }
  if (placed.length === 0) {
    ascent = markMetrics.ascent;
    descent = markMetrics.descent;
  }
  const contentWidth = contentEnd - start;
  const slack = avail - contentWidth;

  let shift = 0;
  let extra = 0;
  if (style.align === 'center') shift = Math.max(0, slack / 2);
  else if (style.align === 'right') shift = Math.max(0, slack);
  else if (style.align === 'justify' && !last && slack > EPSILON) {
    let spaces = 0;
    for (let k = lastTab + 1; k < lastContent; k++) {
      const p = placed[k]!;
      if (p.kind === 'space') spaces += p.text.length;
    }
    if (spaces > 0) extra = slack / spaces;
  }

  const runs: GlyphRun[] = [];
  let added = 0;
  let prevHasSpace = false;
  for (let k = 0; k < placed.length; k++) {
    const p = placed[k]!;
    if (p.kind === 'break') continue;
    const expand = extra > 0 && p.kind === 'space' && k > lastTab && k < lastContent;
    const ws = expand ? extra : 0;
    const width = p.width + (expand ? p.text.length * extra : 0);
    const x = p.x + shift + added;
    added += width - p.width;
    const prev = runs.at(-1);
    if (
      prev &&
      prev.kind === 'text' &&
      (p.kind === 'text' || p.kind === 'space') &&
      sameFont(prev.font, p.font) &&
      (p.kind === 'text' || !prevHasSpace || prev.wordSpacing === ws)
    ) {
      prev.text += p.text;
      prev.width += width;
      prev.end = p.end;
      if (p.kind === 'space') {
        prev.wordSpacing = ws;
        prevHasSpace = true;
      }
      continue;
    }
    const run: GlyphRun = {
      kind: p.kind === 'space' ? 'text' : p.kind,
      text: p.text,
      font: p.font,
      x,
      width,
      start: p.start,
      end: p.end,
      wordSpacing: ws,
    };
    if (p.kind === 'image') run.height = p.ascent;
    if (p.imageId !== undefined) run.imageId = p.imageId;
    if (p.field !== undefined) run.field = p.field;
    runs.push(run);
    prevHasSpace = p.kind === 'space';
  }

  const { height, baseline } = applyLineSpacing(style.lineSpacing, ascent, descent);
  return {
    start: placed[0]?.start ?? lineStart,
    end: placed.at(-1)?.end ?? lineStart,
    x: start,
    width: avail,
    textX: start + shift,
    contentWidth,
    ascent,
    descent,
    height,
    baseline,
    runs,
    last,
  };
}

/** Lays out one paragraph into lines for a column of `width` points. */
export function layoutParagraph(
  para: Paragraph,
  width: number,
  env: ParagraphEnv,
): ParagraphLayout {
  const style = resolveParagraphStyle(para.style);
  const pieces = preparePieces(para, env);
  const c = lineConstraints(style, width, env.defaultTabStop);
  const raw = env.breaker.breakLines(pieces, c, env.measurer);
  const mark = env.measurer.measure('', resolveFont(env.baseFont, para.font));
  const lines: LineLayout[] = [];
  let offset = 0;
  for (let i = 0; i < raw.length; i++) {
    const line = finishLine(raw[i]!, i, i === raw.length - 1, offset, style, c, mark);
    offset = line.end;
    lines.push(line);
  }
  return { style, lines, length: paragraphLength(para) };
}

/** Length of a paragraph in offset units (text code units; atoms count 1). */
export function paragraphLength(para: Paragraph): number {
  let n = 0;
  for (const inline of para.content) n += inline.type === 'text' ? inline.text.length : 1;
  return n;
}
