import { cellKey, keyCol, keyRow } from '../model/address';
import { parseDelimited } from '../model/clipboard';
import { SpreadsheetDocument } from '../model/document';
import { literalText, parseUserInput } from '../model/numberFormat';
import type { Sheet } from '../model/sheet';
import { patchStyle } from '../model/style';

/** Guesses the delimiter from the first lines: tab, semicolon, comma or pipe. */
export function detectDelimiter(text: string): string {
  const sample = text.slice(0, 4096).split(/\r?\n/).slice(0, 10);
  let best = ',';
  let bestScore = -1;
  for (const d of [',', '\t', ';', '|']) {
    const counts = sample.filter(Boolean).map((line) => {
      let n = 0;
      let q = false;
      for (const ch of line) {
        if (ch === '"') q = !q;
        else if (ch === d && !q) n++;
      }
      return n;
    });
    if (!counts.length || counts[0] === 0) continue;
    const consistent = counts.every((c) => c === counts[0]);
    const score = counts[0]! * (consistent ? 2 : 1);
    if (score > bestScore) {
      best = d;
      bestScore = score;
    }
  }
  return best;
}

/** Decodes bytes as UTF-8 (with or without BOM), falling back to Windows-1252. */
export function decodeText(data: Uint8Array): string {
  try {
    return new TextDecoder('utf-8', { fatal: true }).decode(data).replace(/^\uFEFF/, '');
  } catch {
    return new TextDecoder('windows-1252').decode(data);
  }
}

/** Fills a sheet from delimited text, converting numbers, dates and booleans. */
export function loadDelimited(
  doc: SpreadsheetDocument,
  sheet: Sheet,
  text: string,
  delimiter?: string,
): void {
  const rows = parseDelimited(text, delimiter ?? detectDelimiter(text));
  rows.forEach((line, r) => {
    line.forEach((field, c) => {
      if (field === '') return;
      const parsed = parseUserInput(field);
      // CSV formulas are kept as text, never evaluated (prevents formula injection).
      const input =
        typeof parsed.input === 'string' && parsed.input.startsWith('=')
          ? literalText(field)
          : parsed.input;
      if (input === null) return;
      sheet.cells.set(cellKey(r, c), input);
      if (parsed.impliedFormat) {
        const s = patchStyle(undefined, { numFmt: parsed.impliedFormat });
        if (s) sheet.styles.set(cellKey(r, c), s);
      }
    });
  });
}

/** Opens a CSV/TSV file as a one-sheet workbook. */
export function readDelimited(
  data: Uint8Array,
  name: string,
  delimiter?: string,
): SpreadsheetDocument {
  const base =
    name
      .replace(/\.[^.]+$/, '')
      .slice(0, 31)
      .replace(/[\\/?*[\]:]/g, '_') || 'Sheet1';
  const doc = new SpreadsheetDocument([base]);
  const text = decodeText(data);
  const d = delimiter ?? (/\.tsv$/i.test(name) ? '\t' : undefined);
  loadDelimited(doc, doc.sheets[0]!, text, d);
  doc.rebuildEngine();
  doc.dirty = false;
  return doc;
}

function quoteField(text: string, delimiter: string): string {
  return text.includes(delimiter) || /["\r\n]/.test(text) || /^\s|\s$/.test(text)
    ? `"${text.replace(/"/g, '""')}"`
    : text;
}

/** Writes a sheet's displayed values as CSV (or TSV), like Excel's "CSV UTF-8". */
export function writeDelimited(
  doc: SpreadsheetDocument,
  sheet: Sheet,
  delimiter = ',',
): Uint8Array {
  let bottom = -1;
  let right = -1;
  for (const k of sheet.cells.keys()) {
    bottom = Math.max(bottom, keyRow(k));
    right = Math.max(right, keyCol(k));
  }
  const lines: string[] = [];
  for (let r = 0; r <= bottom; r++) {
    const fields: string[] = [];
    for (let c = 0; c <= right; c++) {
      fields.push(
        sheet.cells.has(cellKey(r, c))
          ? quoteField(doc.getDisplay(sheet, r, c).text, delimiter)
          : '',
      );
    }
    lines.push(fields.join(delimiter));
  }
  const text = lines.length ? lines.join('\r\n') + '\r\n' : '';
  const bytes = new TextEncoder().encode(text);
  const out = new Uint8Array(bytes.length + 3);
  out.set([0xef, 0xbb, 0xbf]);
  out.set(bytes, 3);
  return out;
}
