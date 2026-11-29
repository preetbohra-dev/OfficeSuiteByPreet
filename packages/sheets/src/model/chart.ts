import type { CellRange } from './address';
import type { SpreadsheetDocument } from './document';
import type { ChartModel, Sheet } from './sheet';

export interface ChartSeries {
  name: string;
  values: (number | null)[];
  /** Scatter x values. */
  xs?: (number | null)[];
}

export interface ChartData {
  categories: string[];
  series: ChartSeries[];
}

/**
 * Reads chart data like Excel's defaults: a text first row gives series names, a text first
 * column gives categories, and series run down columns unless there are more columns than rows.
 */
export function chartData(
  doc: SpreadsheetDocument,
  sheet: Sheet,
  source: CellRange,
  type: ChartModel['type'],
): ChartData {
  const value = (r: number, c: number) => doc.getValue(sheet, r, c);
  const isLabel = (r: number, c: number) => {
    const v = value(r, c);
    return v === null || typeof v === 'string';
  };
  const rows = source.bottom - source.top + 1;
  const cols = source.right - source.left + 1;
  let headerRow = false;
  for (let c = source.left; c <= source.right; c++) {
    const v = value(source.top, c);
    if (typeof v === 'string') headerRow = true;
  }
  if (rows < 2) headerRow = false;
  let labelCol = cols > 1;
  for (let r = source.top + (headerRow ? 1 : 0); r <= source.bottom; r++) {
    if (!isLabel(r, source.left)) labelCol = false;
  }
  if (type === 'scatter') labelCol = false;
  const dataTop = source.top + (headerRow ? 1 : 0);
  const dataLeft = source.left + (labelCol ? 1 : 0);
  const num = (r: number, c: number): number | null => {
    const v = value(r, c);
    return typeof v === 'number' ? v : typeof v === 'boolean' ? Number(v) : null;
  };
  const text = (r: number, c: number) => doc.getDisplay(sheet, r, c).text;
  const dataRows = source.bottom - dataTop + 1;
  const dataCols = source.right - dataLeft + 1;
  const byColumns = type === 'scatter' || type === 'pie' ? dataRows >= 1 : dataRows >= dataCols;

  if (type === 'scatter') {
    const xs: (number | null)[] = [];
    for (let r = dataTop; r <= source.bottom; r++)
      xs.push(dataCols > 1 ? num(r, dataLeft) : r - dataTop + 1);
    const series: ChartSeries[] = [];
    const start = dataCols > 1 ? dataLeft + 1 : dataLeft;
    for (let c = start; c <= source.right; c++) {
      const values: (number | null)[] = [];
      for (let r = dataTop; r <= source.bottom; r++) values.push(num(r, c));
      series.push({
        name: headerRow ? text(source.top, c) : `Series${series.length + 1}`,
        values,
        xs,
      });
    }
    return { categories: xs.map((x) => (x === null ? '' : String(x))), series };
  }

  const categories: string[] = [];
  const series: ChartSeries[] = [];
  if (byColumns) {
    for (let r = dataTop; r <= source.bottom; r++)
      categories.push(labelCol ? text(r, source.left) : String(r - dataTop + 1));
    for (let c = dataLeft; c <= source.right; c++) {
      const values: (number | null)[] = [];
      for (let r = dataTop; r <= source.bottom; r++) values.push(num(r, c));
      series.push({ name: headerRow ? text(source.top, c) : `Series${series.length + 1}`, values });
    }
  } else {
    for (let c = dataLeft; c <= source.right; c++)
      categories.push(headerRow ? text(source.top, c) : String(c - dataLeft + 1));
    for (let r = dataTop; r <= source.bottom; r++) {
      const values: (number | null)[] = [];
      for (let c = dataLeft; c <= source.right; c++) values.push(num(r, c));
      series.push({ name: labelCol ? text(r, source.left) : `Series${series.length + 1}`, values });
    }
  }
  return { categories, series };
}

/** "Nice" axis ticks covering [min, max]. */
export function niceTicks(min: number, max: number, count = 5): number[] {
  if (!Number.isFinite(min) || !Number.isFinite(max)) return [0, 1];
  if (min === max) {
    if (min === 0) return [0, 1];
    min = Math.min(0, min);
    max = Math.max(0, max);
  }
  const span = max - min;
  const raw = span / count;
  const mag = 10 ** Math.floor(Math.log10(raw));
  const norm = raw / mag;
  const step = (norm < 1.5 ? 1 : norm < 3 ? 2 : norm < 7 ? 5 : 10) * mag;
  const lo = Math.floor(min / step) * step;
  const hi = Math.ceil(max / step) * step;
  const ticks: number[] = [];
  for (let v = lo; v <= hi + step / 2; v += step) ticks.push(Number(v.toPrecision(12)));
  return ticks;
}
