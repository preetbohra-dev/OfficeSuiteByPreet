import type { CellPos, CellRange } from './address';
import { translateFormula, type SpreadsheetDocument } from './document';
import { literalText, parseUserInput, type CellInput } from './numberFormat';
import type { Sheet } from './sheet';
import { mergeStyles, type CellStyle } from './style';

export interface ClipCell {
  input: CellInput | null;
  /** Effective style. */
  style?: CellStyle;
  /** Displayed text, for the system clipboard. */
  text: string;
  /** Evaluated value, for Paste Values. */
  value: CellInput | null;
}

/** A copied block of cells. */
export interface ClipData {
  rows: number;
  cols: number;
  cells: ClipCell[][];
  /** Where it was copied from; formulas move relative to this. */
  origin?: { sheetId: number; row: number; col: number };
  cut?: boolean;
  /** Merges inside the block, relative to its top-left. */
  merges?: CellRange[];
  colWidths?: (number | undefined)[];
}

export type PasteMode = 'all' | 'values' | 'formulas' | 'formats' | 'transpose';

/** Copies a range into clipboard data. */
export function copyRange(doc: SpreadsheetDocument, sheet: Sheet, range: CellRange): ClipData {
  const cells: ClipCell[][] = [];
  for (let row = range.top; row <= range.bottom; row++) {
    const line: ClipCell[] = [];
    for (let col = range.left; col <= range.right; col++) {
      const value = doc.getValue(sheet, row, col);
      const literal =
        value === null || typeof value === 'object' ? (value === null ? null : value.code) : value;
      const style = doc.getStyle(sheet, row, col);
      line.push({
        input: doc.getInput(sheet, row, col),
        style: Object.keys(style).length ? style : undefined,
        text: doc.getDisplay(sheet, row, col).text,
        value: literal,
      });
    }
    cells.push(line);
  }
  const merges = sheet.merges
    .filter(
      (m) =>
        m.top >= range.top &&
        m.bottom <= range.bottom &&
        m.left >= range.left &&
        m.right <= range.right,
    )
    .map((m) => ({
      top: m.top - range.top,
      bottom: m.bottom - range.top,
      left: m.left - range.left,
      right: m.right - range.left,
    }));
  return {
    rows: range.bottom - range.top + 1,
    cols: range.right - range.left + 1,
    cells,
    origin: { sheetId: sheet.id, row: range.top, col: range.left },
    merges,
  };
}

/**
 * Pastes clipboard data at `target`. When the selected range is a multiple of the copied
 * block it is tiled, like Excel. Returns the range that was written.
 */
export function pasteClip(
  doc: SpreadsheetDocument,
  sheet: Sheet,
  target: CellRange,
  clip: ClipData,
  mode: PasteMode = 'all',
): CellRange {
  const transpose = mode === 'transpose';
  const h = transpose ? clip.cols : clip.rows;
  const w = transpose ? clip.rows : clip.cols;
  const selH = target.bottom - target.top + 1;
  const selW = target.right - target.left + 1;
  const tilesY = selH > h && selH % h === 0 ? selH / h : 1;
  const tilesX = selW > w && selW % w === 0 ? selW / w : 1;
  const out: CellRange = {
    top: target.top,
    left: target.left,
    bottom: target.top + h * tilesY - 1,
    right: target.left + w * tilesX - 1,
  };
  doc.transact('Paste', () => {
    for (let ty = 0; ty < tilesY; ty++) {
      for (let tx = 0; tx < tilesX; tx++) {
        for (let r = 0; r < h; r++) {
          for (let c = 0; c < w; c++) {
            const cell = transpose ? clip.cells[c]?.[r] : clip.cells[r]?.[c];
            if (!cell) continue;
            const row = target.top + ty * h + r;
            const col = target.left + tx * w + c;
            const srcRow = (clip.origin?.row ?? 0) + (transpose ? c : r);
            const srcCol = (clip.origin?.col ?? 0) + (transpose ? r : c);
            if (mode !== 'formats') {
              let input = mode === 'values' ? cell.value : cell.input;
              if (typeof input === 'string' && input.startsWith('=') && !clip.cut && clip.origin) {
                input = translateFormula(input, row - srcRow, col - srcCol);
              }
              doc.setInput(sheet, row, col, input);
            }
            if (mode === 'all' || mode === 'formats' || mode === 'transpose') {
              doc.setCellStyle(sheet, row, col, cell.style ? mergeStyles(cell.style) : undefined);
            }
          }
        }
        if ((mode === 'all' || mode === 'formats') && clip.merges?.length) {
          const added = clip.merges.map((m) => ({
            top: m.top + target.top + ty * h,
            bottom: m.bottom + target.top + ty * h,
            left: m.left + target.left + tx * w,
            right: m.right + target.left + tx * w,
          }));
          doc.setSheetProp(sheet, 'merges', [...sheet.merges, ...added]);
        }
      }
    }
  });
  return out;
}

/** Clears the source of a cut once it has been pasted somewhere else. */
export function finishCut(
  doc: SpreadsheetDocument,
  clip: ClipData,
  dest: CellRange,
  destSheet: Sheet,
) {
  if (!clip.cut || !clip.origin) return;
  const sheet = doc.sheetById(clip.origin.sheetId);
  if (!sheet) return;
  doc.transact('Cut', () => {
    for (let r = 0; r < clip.rows; r++) {
      for (let c = 0; c < clip.cols; c++) {
        const row = clip.origin!.row + r;
        const col = clip.origin!.col + c;
        const insideDest =
          sheet === destSheet &&
          row >= dest.top &&
          row <= dest.bottom &&
          col >= dest.left &&
          col <= dest.right;
        if (insideDest) continue;
        doc.setInput(sheet, row, col, null);
        doc.setCellStyle(sheet, row, col, undefined);
      }
    }
  });
}

// ---------- System clipboard formats ----------

function quoteTsv(text: string): string {
  return /[\t\n\r"]/.test(text) ? `"${text.replace(/"/g, '""')}"` : text;
}

export function clipToTsv(clip: ClipData): string {
  return (
    clip.cells.map((line) => line.map((c) => quoteTsv(c.text)).join('\t')).join('\r\n') + '\r\n'
  );
}

function escapeHtml(s: string): string {
  return s.replace(
    /[&<>"]/g,
    (ch) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[ch]!,
  );
}

function cssFor(style: CellStyle | undefined): string {
  if (!style) return '';
  const parts: string[] = [];
  if (style.bold) parts.push('font-weight:bold');
  if (style.italic) parts.push('font-style:italic');
  const deco = [style.underline && 'underline', style.strike && 'line-through'].filter(Boolean);
  if (deco.length) parts.push(`text-decoration:${deco.join(' ')}`);
  if (style.color) parts.push(`color:${style.color}`);
  if (style.fill) parts.push(`background:${style.fill}`);
  if (style.font) parts.push(`font-family:${style.font}`);
  if (style.size) parts.push(`font-size:${style.size}pt`);
  if (style.hAlign) parts.push(`text-align:${style.hAlign}`);
  return parts.join(';');
}

export function clipToHtml(clip: ClipData): string {
  const rows = clip.cells
    .map(
      (line) =>
        '<tr>' +
        line
          .map((c) => {
            const css = cssFor(c.style);
            return `<td${css ? ` style="${css}"` : ''}>${escapeHtml(c.text)}</td>`;
          })
          .join('') +
        '</tr>',
    )
    .join('');
  return `<html><body><table>${rows}</table></body></html>`;
}

/** Parses delimiter-separated text with Excel/RFC 4180 quoting. */
export function parseDelimited(text: string, delimiter = '\t'): string[][] {
  const rows: string[][] = [];
  let row: string[] = [];
  let field = '';
  let i = 0;
  let quoted = false;
  let fieldStart = true;
  const t = text.startsWith('﻿') ? text.slice(1) : text;
  while (i < t.length) {
    const ch = t[i]!;
    if (quoted) {
      if (ch === '"') {
        if (t[i + 1] === '"') {
          field += '"';
          i += 2;
          continue;
        }
        quoted = false;
        i++;
        continue;
      }
      field += ch;
      i++;
      continue;
    }
    if (ch === '"' && fieldStart) {
      quoted = true;
      fieldStart = false;
      i++;
      continue;
    }
    if (ch === delimiter) {
      row.push(field);
      field = '';
      fieldStart = true;
      i++;
      continue;
    }
    if (ch === '\r' || ch === '\n') {
      row.push(field);
      rows.push(row);
      row = [];
      field = '';
      fieldStart = true;
      i += ch === '\r' && t[i + 1] === '\n' ? 2 : 1;
      continue;
    }
    field += ch;
    fieldStart = false;
    i++;
  }
  if (field !== '' || row.length) {
    row.push(field);
    rows.push(row);
  }
  return rows;
}

/** Builds clipboard data from plain text (TSV), converting numbers and dates. */
export function clipFromText(text: string): ClipData {
  return clipFromGrid(parseDelimited(text, '\t'));
}

function clipFromGrid(grid: string[][], styles?: (CellStyle | undefined)[][]): ClipData {
  const cols = Math.max(1, ...grid.map((r) => r.length));
  const cells = grid.map((line, r) =>
    Array.from({ length: cols }, (_, c): ClipCell => {
      const text = line[c] ?? '';
      const parsed = parseUserInput(text);
      // Formulas from other apps arrive as text; keep them as text.
      const input =
        typeof parsed.input === 'string' && parsed.input.startsWith('=')
          ? literalText(text)
          : parsed.input;
      const base = styles?.[r]?.[c];
      const style = parsed.impliedFormat ? { ...base, numFmt: parsed.impliedFormat } : base;
      return { input, value: input, text, style };
    }),
  );
  return { rows: cells.length, cols, cells };
}

function styleFromCss(el: Element): CellStyle | undefined {
  const css = (el.getAttribute('style') ?? '').toLowerCase();
  const style: CellStyle = {};
  const get = (prop: string) =>
    new RegExp(`(?:^|;)\\s*${prop}\\s*:\\s*([^;]+)`).exec(css)?.[1]?.trim();
  const weight = get('font-weight');
  if (weight === 'bold' || Number(weight) >= 600 || el.querySelector('b,strong')) style.bold = true;
  if (get('font-style') === 'italic' || el.querySelector('i,em')) style.italic = true;
  const deco = get('text-decoration') ?? '';
  if (deco.includes('underline') || el.querySelector('u')) style.underline = true;
  if (deco.includes('line-through')) style.strike = true;
  const color = get('color');
  if (color && /^#[0-9a-f]{6}$/.test(color)) style.color = color.toUpperCase();
  const bg = get('background-color') ?? get('background');
  if (bg && /^#[0-9a-f]{6}$/.test(bg)) style.fill = bg.toUpperCase();
  return Object.keys(style).length ? style : undefined;
}

/** Builds clipboard data from an HTML table (e.g. copied from a browser or another sheet). */
export function clipFromHtml(html: string): ClipData | undefined {
  if (typeof DOMParser === 'undefined') return undefined;
  const doc = new DOMParser().parseFromString(html, 'text/html');
  const table = doc.querySelector('table');
  if (!table) return undefined;
  const grid: string[][] = [];
  const styles: (CellStyle | undefined)[][] = [];
  for (const tr of Array.from(table.querySelectorAll('tr'))) {
    const line: string[] = [];
    const st: (CellStyle | undefined)[] = [];
    for (const td of Array.from(tr.querySelectorAll('td,th'))) {
      const span = Math.max(1, Number(td.getAttribute('colspan')) || 1);
      line.push((td.textContent ?? '').replace(/\u00a0/g, ' ').trim());
      st.push(styleFromCss(td));
      for (let i = 1; i < span; i++) {
        line.push('');
        st.push(undefined);
      }
    }
    grid.push(line);
    styles.push(st);
  }
  if (!grid.length) return undefined;
  return clipFromGrid(grid, styles);
}

/** Top-left of a paste target. */
export function pasteAnchor(range: CellRange): CellPos {
  return { row: range.top, col: range.left };
}
