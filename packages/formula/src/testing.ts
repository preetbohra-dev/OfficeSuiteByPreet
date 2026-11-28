import { Workbook, type CellInput } from './workbook';
import type { Scalar } from './types';

/** Fixed clock used by tests: 2024-03-05 14:30 local time. */
export const TEST_NOW = new Date(2024, 2, 5, 14, 30, 0);

export function testWorkbook(cells: Record<string, CellInput> = {}): Workbook {
  const wb = new Workbook({ now: () => TEST_NOW, random: () => 0.5 });
  for (const [address, value] of Object.entries(cells)) wb.set(address, value);
  return wb;
}

/** Evaluates one formula in cell `at` of a workbook seeded with `cells`. */
export function calc(formula: string, cells: Record<string, CellInput> = {}, at = 'Z100'): Scalar {
  const wb = testWorkbook(cells);
  wb.set(at, formula.startsWith('=') ? formula : `=${formula}`);
  return wb.get(at);
}

/** Like `calc`, but returns error codes as strings for terser assertions. */
export function calcShow(formula: string, cells?: Record<string, CellInput>, at?: string): unknown {
  const v = calc(formula, cells, at);
  return v !== null && typeof v === 'object' ? v.code : v;
}
