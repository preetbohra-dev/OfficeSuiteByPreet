import { isError, parseNumberText, type Scalar } from '@workdeck/formula';
import { inRange, type CellRange } from './address';
import { forEachIn, type SpreadsheetDocument } from './document';
import type { CondRule, CondStyle, Sheet } from './sheet';

function hex(c: string): [number, number, number] {
  const h = c.replace('#', '');
  return [0, 2, 4].map((i) => parseInt(h.slice(i, i + 2), 16)) as [number, number, number];
}

function mix(a: string, b: string, t: number): string {
  const x = hex(a);
  const y = hex(b);
  return (
    '#' +
    x
      .map((v, i) => Math.round(v + (y[i]! - v) * t))
      .map((v) => v.toString(16).padStart(2, '0'))
      .join('')
      .toUpperCase()
  );
}

function asNumber(text: string): number | undefined {
  return parseNumberText(text);
}

function compareCell(value: Scalar, target: string): number | undefined {
  const n = asNumber(target);
  if (typeof value === 'number' && n !== undefined) return value - n;
  if (typeof value === 'string' && n === undefined) {
    return value.toLowerCase().localeCompare(target.toLowerCase());
  }
  return undefined;
}

interface RuleCache {
  min?: number;
  max?: number;
  counts?: Map<string, number>;
}

/**
 * Evaluates a sheet's conditional formatting. Create one per render pass; range statistics
 * (colour-scale bounds, duplicate counts) are computed lazily and cached.
 */
export class ConditionalEvaluator {
  private readonly cache = new Map<string, RuleCache>();

  constructor(
    private readonly doc: SpreadsheetDocument,
    private readonly sheet: Sheet,
  ) {}

  private stats(rule: CondRule): RuleCache {
    let c = this.cache.get(rule.id);
    if (c) return c;
    c = {};
    const values: Scalar[] = [];
    for (const r of rule.ranges) {
      const clipped = this.clip(r);
      if (clipped)
        forEachIn(this.sheet.cells, clipped, (row, col) =>
          values.push(this.doc.getValue(this.sheet, row, col)),
        );
    }
    if (rule.type === 'colorScale') {
      const nums = values.filter((v): v is number => typeof v === 'number');
      if (nums.length) {
        c.min = Math.min(...nums);
        c.max = Math.max(...nums);
      }
    } else if (rule.type === 'duplicate') {
      c.counts = new Map();
      for (const v of values) {
        if (v === null || v === '') continue;
        const k = typeof v === 'string' ? v.toLowerCase() : String(v);
        c.counts.set(k, (c.counts.get(k) ?? 0) + 1);
      }
    }
    this.cache.set(rule.id, c);
    return c;
  }

  private clip(r: CellRange): CellRange | undefined {
    return this.doc.clipToUsed(this.sheet, r);
  }

  /** Combined highlight for a cell; later rules lose to earlier ones (Excel priority). */
  styleAt(row: number, col: number): CondStyle | undefined {
    const rules = this.sheet.condFormats;
    if (!rules.length) return undefined;
    let out: CondStyle | undefined;
    for (const rule of rules) {
      if (!rule.ranges.some((r) => inRange(r, row, col))) continue;
      const s = this.evaluate(rule, row, col);
      if (s) out = { ...s, ...out };
    }
    return out;
  }

  private evaluate(rule: CondRule, row: number, col: number): CondStyle | undefined {
    const value = this.doc.getValue(this.sheet, row, col);
    if (isError(value)) return undefined;
    switch (rule.type) {
      case 'cellIs': {
        if (value === null) return undefined;
        const a = compareCell(value, rule.values[0]);
        if (a === undefined) return undefined;
        let ok: boolean;
        switch (rule.operator) {
          case 'gt':
            ok = a > 0;
            break;
          case 'lt':
            ok = a < 0;
            break;
          case 'ge':
            ok = a >= 0;
            break;
          case 'le':
            ok = a <= 0;
            break;
          case 'eq':
            ok = a === 0;
            break;
          case 'ne':
            ok = a !== 0;
            break;
          case 'between': {
            const b = compareCell(value, rule.values[1] ?? rule.values[0]);
            ok = b !== undefined && ((a >= 0 && b <= 0) || (a <= 0 && b >= 0));
            break;
          }
        }
        return ok ? rule.style : undefined;
      }
      case 'containsText': {
        if (value === null) return undefined;
        const text = this.doc.getDisplay(this.sheet, row, col).text.toLowerCase();
        return text.includes(rule.text.toLowerCase()) ? rule.style : undefined;
      }
      case 'duplicate': {
        if (value === null || value === '') return undefined;
        const k = typeof value === 'string' ? value.toLowerCase() : String(value);
        const n = this.stats(rule).counts?.get(k) ?? 0;
        return (rule.unique ? n === 1 : n > 1) ? rule.style : undefined;
      }
      case 'colorScale': {
        if (typeof value !== 'number') return undefined;
        const { min, max } = this.stats(rule);
        if (min === undefined || max === undefined) return undefined;
        const t = max === min ? 0.5 : (value - min) / (max - min);
        const [lo, a, b] = rule.colors;
        if (b === undefined) return { fill: mix(lo, a, t) };
        return { fill: t < 0.5 ? mix(lo, a, t * 2) : mix(a, b, (t - 0.5) * 2) };
      }
    }
  }
}

/** Highlight presets offered by the Highlight Cells Rules dialogs. */
export const COND_PRESETS: { id: string; label: string; style: CondStyle }[] = [
  {
    id: 'lightRed',
    label: 'Light Red Fill with Dark Red Text',
    style: { fill: '#FFC7CE', color: '#9C0006' },
  },
  {
    id: 'yellow',
    label: 'Yellow Fill with Dark Yellow Text',
    style: { fill: '#FFEB9C', color: '#9C5700' },
  },
  {
    id: 'green',
    label: 'Green Fill with Dark Green Text',
    style: { fill: '#C6EFCE', color: '#006100' },
  },
  { id: 'redFill', label: 'Light Red Fill', style: { fill: '#FFC7CE' } },
  { id: 'redText', label: 'Red Text', style: { color: '#9C0006' } },
  { id: 'redBorder', label: 'Bold Red Text', style: { color: '#FF0000', bold: true } },
];

export const COLOR_SCALES: {
  id: string;
  label: string;
  colors: [string, string] | [string, string, string];
}[] = [
  { id: 'gyr', label: 'Green - Yellow - Red', colors: ['#F8696B', '#FFEB84', '#63BE7B'] },
  { id: 'ryg', label: 'Red - Yellow - Green', colors: ['#63BE7B', '#FFEB84', '#F8696B'] },
  { id: 'gwr', label: 'Green - White - Red', colors: ['#F8696B', '#FCFCFF', '#63BE7B'] },
  { id: 'bwr', label: 'Blue - White - Red', colors: ['#F8696B', '#FCFCFF', '#5A8AC6'] },
  { id: 'wg', label: 'White - Green', colors: ['#FCFCFF', '#63BE7B'] },
  { id: 'wr', label: 'White - Red', colors: ['#FCFCFF', '#F8696B'] },
];
