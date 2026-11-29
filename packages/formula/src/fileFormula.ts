import { formatFormula } from './format';
import { parse } from './parser';
import { mapNodes } from './references';

/**
 * Functions newer than Excel 2007, which .xlsx files store with a `_xlfn.` prefix (and
 * `_xlfn._xlws.` for SORT and FILTER). Without it Excel shows #NAME?.
 */
const FUTURE = new Set([
  'ANCHORARRAY',
  'CONCAT',
  'DAYS',
  'FILTER',
  'IFNA',
  'IFS',
  'LET',
  'MAXIFS',
  'MINIFS',
  'MODE.SNGL',
  'SEQUENCE',
  'SORT',
  'STDEV.P',
  'STDEV.S',
  'SWITCH',
  'TEXTJOIN',
  'UNIQUE',
  'VAR.P',
  'VAR.S',
  'XLOOKUP',
  'XMATCH',
  'XOR',
]);
const WORKSHEET = new Set(['FILTER', 'SORT']);
const PREFIX = /^_xlfn\.(_xlws\.)?/i;

/** Renames function calls; text without any renamed call is returned as it was. */
function rename(text: string, fn: (name: string) => string): string {
  let changed = false;
  try {
    const ast = mapNodes(parse(text), (n) => {
      if (n.type !== 'call' || fn(n.name) === n.name) return n;
      changed = true;
      return { ...n, name: fn(n.name) };
    });
    return changed ? formatFormula(ast) : text;
  } catch {
    return text;
  }
}

/** Formula text (without `=`) as an .xlsx file stores it. */
export function toFileFormula(text: string): string {
  return rename(text, (name) => {
    const upper = name.toUpperCase();
    if (!FUTURE.has(upper)) return name;
    return (WORKSHEET.has(upper) ? '_xlfn._xlws.' : '_xlfn.') + upper;
  });
}

/** Formula text read from an .xlsx file, without the `_xlfn.` prefixes. */
export function fromFileFormula(text: string): string {
  return /_xlfn\./i.test(text) ? rename(text, (name) => name.replace(PREFIX, '')) : text;
}
