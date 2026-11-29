import { DAY_NAMES, MONTH_NAMES } from '@workdeck/formula';
import { cellKey, type CellRange } from './address';
import { translateFormula, type SpreadsheetDocument } from './document';
import { isDateFormat, type CellInput } from './numberFormat';
import type { Sheet } from './sheet';
import type { CellStyle } from './style';

export type FillDirection = 'down' | 'up' | 'right' | 'left';

const LISTS: string[][] = [
  [...DAY_NAMES],
  DAY_NAMES.map((d) => d.slice(0, 3)),
  [...MONTH_NAMES],
  MONTH_NAMES.map((m) => m.slice(0, 3)),
];

function matchCase(sample: string, word: string): string {
  if (sample === sample.toUpperCase()) return word.toUpperCase();
  if (sample === sample.toLowerCase()) return word.toLowerCase();
  return word;
}

interface SourceItem {
  input: CellInput | null;
  style?: CellStyle;
}

/** Produces the value for step `n` (0-based past the source) of one fill line. */
export function seriesGenerator(
  items: SourceItem[],
  isDate: boolean,
  series = true,
): (n: number, offset: number) => CellInput | null {
  const inputs = items.map((i) => i.input);
  const count = inputs.length;
  const nums = inputs.every((v) => typeof v === 'number') ? (inputs as number[]) : undefined;
  if (series && nums && (count >= 2 || isDate)) {
    let step = 1;
    let intercept = nums[0]!;
    if (count >= 2) {
      // Least-squares linear trend, as Excel's AutoFill does.
      const xs = nums.map((_, i) => i);
      const mx = (count - 1) / 2;
      const my = nums.reduce((a, b) => a + b, 0) / count;
      let sxy = 0;
      let sxx = 0;
      for (let i = 0; i < count; i++) {
        sxy += (xs[i]! - mx) * (nums[i]! - my);
        sxx += (xs[i]! - mx) ** 2;
      }
      step = sxy / sxx;
      intercept = my - step * mx;
    }
    return (_n, offset) => Number((intercept + step * offset).toPrecision(15));
  }
  // Text with a trailing number ("Item 1", "Q1") increments; named lists cycle.
  if (series && count >= 1) {
    const allText = inputs.every((v) => typeof v === 'string' && !v.startsWith('='));
    if (allText) {
      const texts = inputs as string[];
      for (const list of LISTS) {
        const lower = list.map((w) => w.toLowerCase());
        const idx = texts.map((t) => lower.indexOf(t.toLowerCase()));
        if (idx.every((i) => i >= 0)) {
          const stepL = count >= 2 ? idx[1]! - idx[0]! || 1 : 1;
          return (_n, offset) => {
            const i = (((idx[0]! + stepL * offset) % list.length) + list.length) % list.length;
            return matchCase(texts[0]!, list[i]!);
          };
        }
      }
      const parts = texts.map((t) => /^(.*?)(\d+)$/.exec(t));
      if (parts.every((p) => p) && parts.every((p) => p![1] === parts[0]![1])) {
        const ns = parts.map((p) => Number(p![2]));
        const stepN = count >= 2 ? ns[1]! - ns[0]! : 1;
        const width = parts[0]![2]!.length;
        return (_n, offset) => {
          const v = Math.abs(ns[0]! + stepN * offset);
          const digits = parts[0]![2]!.startsWith('0') ? String(v).padStart(width, '0') : String(v);
          return parts[0]![1] + digits;
        };
      }
    }
  }
  return (n) => inputs[((n % count) + count) % count] ?? null;
}

/**
 * Fills `target` (which extends `source` in one direction) from the source cells: number and
 * date series, text series, copies, and formulas with relative references moved.
 */
export function fillRange(
  doc: SpreadsheetDocument,
  sheet: Sheet,
  source: CellRange,
  target: CellRange,
  opts: { series?: boolean; formatsOnly?: boolean; valuesOnly?: boolean } = {},
): void {
  const vertical = target.left === source.left && target.right === source.right;
  const direction: FillDirection = vertical
    ? target.top < source.top
      ? 'up'
      : 'down'
    : target.left < source.left
      ? 'left'
      : 'right';
  doc.transact('Fill', () => {
    const lines = vertical ? source.right - source.left + 1 : source.bottom - source.top + 1;
    const len = vertical ? source.bottom - source.top + 1 : source.right - source.left + 1;
    for (let line = 0; line < lines; line++) {
      const items: SourceItem[] = [];
      const posOf = (i: number) =>
        vertical
          ? { row: source.top + i, col: source.left + line }
          : { row: source.top + line, col: source.left + i };
      for (let i = 0; i < len; i++) {
        const p = posOf(i);
        items.push({
          input: doc.getInput(sheet, p.row, p.col),
          style: sheet.styles.get(cellKey(p.row, p.col)),
        });
      }
      const first = posOf(0);
      const isDate = isDateFormat(doc.getStyle(sheet, first.row, first.col).numFmt);
      const hasFormula = items.some(
        (it) => typeof it.input === 'string' && it.input.startsWith('='),
      );
      const gen = seriesGenerator(items, isDate, opts.series !== false && !hasFormula);
      const forward = direction === 'down' || direction === 'right';
      const tStart = vertical ? target.top : target.left;
      const tEnd = vertical ? target.bottom : target.right;
      const sStart = vertical ? source.top : source.left;
      const sEnd = vertical ? source.bottom : source.right;
      for (let t = tStart; t <= tEnd; t++) {
        if (t >= sStart && t <= sEnd) continue;
        const offset = t - sStart; // position relative to the first source cell
        const n = forward ? t - sEnd - 1 : t - sStart; // negative going backwards
        const srcIdx = ((offset % len) + len) % len;
        const src = items[srcIdx]!;
        const row = vertical ? t : source.top + line;
        const col = vertical ? source.left + line : t;
        if (!opts.formatsOnly) {
          let input: CellInput | null;
          if (typeof src.input === 'string' && src.input.startsWith('=')) {
            const sp = posOf(srcIdx);
            input = translateFormula(src.input, row - sp.row, col - sp.col);
          } else {
            input = gen(forward ? n + len : n, offset);
          }
          doc.setInput(sheet, row, col, input);
        }
        if (!opts.valuesOnly) doc.setCellStyle(sheet, row, col, src.style);
      }
    }
  });
}
