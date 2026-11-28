import { readCoreProperties } from '../core-properties';
import { openDocument } from '../detect';
import { ANY_NS, REL } from '../namespaces';
import type { OpcPackage } from '../opc';
import {
  findChild,
  findChildren,
  getAttribute,
  getAttributeNS,
  isElement,
  textContent,
  type XmlElement,
} from '../xml';
import { formatCellRef, parseCellRef } from './cell-ref';
import {
  decodeExcelString,
  type CellValue,
  type XlsxCell,
  type XlsxSheet,
  type XlsxWorkbook,
} from './model';

const X = ANY_NS.x;

/** Text of a string item (`<si>` or `<is>`): plain `<t>` or rich-text runs, ignoring phonetics. */
function stringItemText(si: XmlElement): string {
  const t = findChild(si, X, 't');
  if (t) return decodeExcelString(textContent(t));
  let out = '';
  for (const r of findChildren(si, X, 'r')) {
    const rt = findChild(r, X, 't');
    if (rt) out += textContent(rt);
  }
  return decodeExcelString(out);
}

function readSharedStrings(pkg: OpcPackage, workbookPart: string): string[] {
  const part = pkg.findRelatedPart(workbookPart, REL.sharedStrings);
  if (!part || !pkg.hasPart(part)) return [];
  return findChildren(pkg.readXml(part).root, X, 'si').map(stringItemText);
}

function cellValue(c: XmlElement, sharedStrings: string[]): CellValue {
  const type = getAttribute(c, 't') ?? 'n';
  if (type === 'inlineStr') {
    const is = findChild(c, X, 'is');
    return is ? stringItemText(is) : '';
  }
  const v = findChild(c, X, 'v');
  if (!v) return null;
  const text = textContent(v);
  switch (type) {
    case 's':
      return sharedStrings[Number(text)] ?? '';
    case 'str':
    case 'd':
      return decodeExcelString(text);
    case 'b':
      return text.trim() === '1' || text.trim() === 'true';
    case 'e':
      return { error: text };
    default:
      return text.trim() === '' ? null : Number(text);
  }
}

function readSheetCells(root: XmlElement, sharedStrings: string[]): XlsxCell[] {
  const cells: XlsxCell[] = [];
  const sheetData = findChild(root, X, 'sheetData');
  if (!sheetData) return cells;
  let row = -1;
  for (const r of findChildren(sheetData, X, 'row')) {
    const rowAttr = Number(getAttribute(r, 'r'));
    row = Number.isInteger(rowAttr) && rowAttr > 0 ? rowAttr - 1 : row + 1;
    let col = -1;
    for (const c of findChildren(r, X, 'c')) {
      const pos = parseCellRef(getAttribute(c, 'r') ?? '');
      if (pos) {
        row = pos.row;
        col = pos.col;
      } else {
        col++;
      }
      const cell: XlsxCell = {
        ref: formatCellRef({ row, col }),
        row,
        col,
        value: cellValue(c, sharedStrings),
      };
      const f = findChild(c, X, 'f');
      if (f) {
        const formula = textContent(f);
        if (formula) cell.formula = formula;
        const kind = getAttribute(f, 't');
        cell.formulaKind =
          kind === 'shared' || kind === 'array' || kind === 'dataTable' ? kind : 'normal';
        const si = getAttribute(f, 'si');
        if (si !== undefined) cell.sharedIndex = Number(si);
      }
      cells.push(cell);
    }
  }
  return cells;
}

/** Reads sheet names, shared strings and cell values/formulas of an .xlsx (or .xlsm/.xltx). */
export function readXlsx(input: Uint8Array | OpcPackage): XlsxWorkbook {
  const { pkg, info } = openDocument(input, 'spreadsheet');
  const workbook = pkg.readXml(info.mainPart).root;
  const sharedStrings = readSharedStrings(pkg, info.mainPart);
  const sheets: XlsxSheet[] = [];
  const sheetsEl = findChild(workbook, X, 'sheets');
  for (const s of sheetsEl ? sheetsEl.children : []) {
    if (!isElement(s, X, 'sheet')) continue;
    const relId = getAttributeNS(s, ANY_NS.r, 'id');
    const rel = relId === undefined ? undefined : pkg.getRelationship(info.mainPart, relId);
    if (!rel?.targetPart || !pkg.hasPart(rel.targetPart)) continue;
    const state = getAttribute(s, 'state');
    sheets.push({
      name: getAttribute(s, 'name') ?? '',
      partName: rel.targetPart,
      state: state === 'hidden' || state === 'veryHidden' ? state : 'visible',
      cells: readSheetCells(pkg.readXml(rel.targetPart).root, sharedStrings),
    });
  }
  return { sheets, sharedStrings, coreProperties: readCoreProperties(pkg) };
}
