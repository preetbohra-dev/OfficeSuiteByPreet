import {
  childElements,
  findChild,
  formatCellRef,
  isElement,
  type CellValue,
  type XlsxBorder,
  type XlsxBorderSide,
  type XlsxCell,
  type XlsxCellFormat,
  type XlsxColumn,
  type XlsxDefinedName,
  type XlsxRow,
  type XlsxSheet,
  type XlsxWorkbook,
  type XmlElement,
  type XmlNode,
} from '@workdeck/formats-ooxml';
import { fromOpenFormula } from './ods-formula';
import { dataStyleCode } from './ods-numfmt';
import { attr, hexColor, MIMETYPES, ODF, readMeta, readOdfPackage, toPt } from './package';
import { OdfStyles, runProperties } from './styles';

/** Excel's grid; ODS files pad sheets with huge repeat counts up to it. */
const MAX_ROWS = 1_048_576;
const MAX_COLS = 16_384;
/** A repeated non-empty cell or row is written out at most this many times. */
const MAX_REPEAT = 10_000;

const is = (node: XmlNode, ns: string, local: string): boolean => isElement(node, ns, local);

/** Points to Excel column-width characters (Calibri 11: 7px a character). */
const ptToChars = (pt: number) => Math.round(((pt * 4) / 3 / 7) * 256) / 256;

/** Days since 1899-12-30 (Excel's 1900 system) for an ISO date or date-time. */
function dateSerial(iso: string): number | undefined {
  const m = /^(-?\d{4,})-(\d\d)-(\d\d)(?:T(\d\d):(\d\d)(?::(\d\d(?:\.\d+)?))?)?/.exec(iso);
  if (!m) return undefined;
  const ms =
    Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3]), Number(m[4] ?? 0), Number(m[5] ?? 0)) +
    Number(m[6] ?? 0) * 1000;
  const serial = ms / 86_400_000 + 25_569;
  // Excel's phantom 29 Feb 1900 shifts earlier dates down by one.
  return serial < 61 ? serial - 1 : serial;
}

/** An ISO duration such as `PT13H30M00S` as a fraction of a day. */
function durationDays(iso: string): number | undefined {
  const m = /^(-)?P(?:(\d+)D)?T?(?:(\d+)H)?(?:(\d+)M)?(?:(\d+(?:\.\d+)?)S)?$/.exec(iso.trim());
  if (!m) return undefined;
  const days =
    Number(m[2] ?? 0) +
    Number(m[3] ?? 0) / 24 +
    Number(m[4] ?? 0) / 1440 +
    Number(m[5] ?? 0) / 86400;
  return m[1] ? -days : days;
}

function cellValue(cell: XmlElement): CellValue {
  const type = attr(cell, ODF.office, 'value-type') ?? attr(cell, ODF.of, 'value-type');
  switch (type) {
    case 'float':
    case 'percentage':
    case 'currency':
      return Number(attr(cell, ODF.office, 'value') ?? 0);
    case 'date':
      return dateSerial(attr(cell, ODF.office, 'date-value') ?? '') ?? null;
    case 'time':
      return durationDays(attr(cell, ODF.office, 'time-value') ?? '') ?? null;
    case 'boolean':
      return attr(cell, ODF.office, 'boolean-value') === 'true';
    case 'string': {
      const value = attr(cell, ODF.office, 'string-value');
      return value ?? cellText(cell);
    }
    default: {
      const text = cellText(cell);
      return text === '' ? null : text;
    }
  }
}

function inlineText(node: XmlNode): string {
  if (node.type === 'text' || node.type === 'cdata') return node.value;
  if (node.type !== 'element') return '';
  if (is(node, ODF.text, 's')) return ' '.repeat(Number(attr(node, ODF.text, 'c') ?? 1) || 1);
  if (is(node, ODF.text, 'tab')) return '\t';
  if (is(node, ODF.text, 'line-break')) return '\n';
  if (is(node, ODF.office, 'annotation')) return '';
  return node.children.map(inlineText).join('');
}

function cellText(cell: XmlElement): string {
  return childElements(cell)
    .filter((p) => is(p, ODF.text, 'p'))
    .map(inlineText)
    .join('\n');
}

const BORDER_STYLES: Record<string, XlsxBorderSide['style']> = {
  solid: 'thin',
  dashed: 'dashed',
  dotted: 'dotted',
  double: 'double',
};

/** `0.06pt solid #000000` as an Excel border side. */
function borderSide(value: string | undefined): XlsxBorderSide | undefined {
  if (!value || value === 'none') return undefined;
  const parts = value.split(/\s+/);
  const width = toPt(parts.find((p) => toPt(p) !== undefined)) ?? 0.5;
  const kind = parts.find((p) => p in BORDER_STYLES || p === 'solid') ?? 'solid';
  let style = BORDER_STYLES[kind] ?? 'thin';
  if (style === 'thin' && width > 2) style = 'thick';
  else if (style === 'thin' && width > 1) style = 'medium';
  const color = hexColor(parts.find((p) => p.startsWith('#')));
  return color ? { style, color: `#${color}` } : { style };
}

const H_ALIGN: Record<string, NonNullable<XlsxCellFormat['alignment']>['horizontal']> = {
  start: 'left',
  left: 'left',
  center: 'center',
  end: 'right',
  right: 'right',
  justify: 'justify',
};
const V_ALIGN: Record<string, NonNullable<XlsxCellFormat['alignment']>['vertical']> = {
  top: 'top',
  middle: 'center',
  bottom: 'bottom',
};

/** A table-cell style as an Excel cell format. */
function cellFormat(styles: OdfStyles, name: string | undefined): XlsxCellFormat {
  const out: XlsxCellFormat = {};
  if (!name) return out;
  const text = runProperties(styles, styles.properties('table-cell', name, 'text-properties'));
  const font: NonNullable<XlsxCellFormat['font']> = {};
  // Calibri 11pt is Sheets' own default (and what Workdeck writes as the file's default).
  if (text.font && text.font !== 'Calibri') font.name = text.font;
  if (text.fontSize && text.fontSize !== 11) font.size = text.fontSize;
  if (text.bold) font.bold = true;
  if (text.italic) font.italic = true;
  if (text.underline) font.underline = true;
  if (text.strike) font.strike = true;
  if (text.color) font.color = `#${text.color}`;
  if (Object.keys(font).length) out.font = font;

  const alignment: NonNullable<XlsxCellFormat['alignment']> = {};
  const border: XlsxBorder = {};
  for (const p of styles.properties('table-cell', name, 'table-cell-properties')) {
    const fill = hexColor(attr(p, ODF.fo, 'background-color'));
    if (fill) out.fill = `#${fill}`;
    const all = borderSide(attr(p, ODF.fo, 'border'));
    for (const side of ['left', 'right', 'top', 'bottom'] as const) {
      const own = attr(p, ODF.fo, `border-${side}`);
      const value = own !== undefined ? borderSide(own) : all;
      if (value) border[side] = value;
      else if (own === 'none' || attr(p, ODF.fo, 'border') === 'none') delete border[side];
    }
    const v = V_ALIGN[attr(p, ODF.style, 'vertical-align') ?? ''];
    if (v) alignment.vertical = v;
    if (attr(p, ODF.fo, 'wrap-option') === 'wrap') alignment.wrapText = true;
  }
  for (const p of styles.properties('table-cell', name, 'paragraph-properties')) {
    const h = H_ALIGN[attr(p, ODF.fo, 'text-align') ?? ''];
    if (h) alignment.horizontal = h;
    const indent = toPt(attr(p, ODF.fo, 'margin-left'));
    if (indent) alignment.indent = Math.round(indent / 10);
  }
  if (Object.keys(alignment).length) out.alignment = alignment;
  if (Object.keys(border).length) out.border = border;
  const dataStyle = styles
    .chain('table-cell', name)
    .map((s) => attr(s.element, ODF.style, 'data-style-name'))
    .find(Boolean);
  const numFmt = dataStyleCode(styles.dataStyles, dataStyle);
  if (numFmt) out.numFmt = numFmt;
  return out;
}

interface SheetContext {
  styles: OdfStyles;
  formats: XlsxCellFormat[];
  formatIds: Map<string, number>;
}

function formatIndex(ctx: SheetContext, name: string | undefined): number | undefined {
  if (!name) return undefined;
  let id = ctx.formatIds.get(name);
  if (id === undefined) {
    const f = cellFormat(ctx.styles, name);
    id = Object.keys(f).length ? ctx.formats.push(f) - 1 : 0;
    ctx.formatIds.set(name, id);
  }
  return id || undefined;
}

function readTable(ctx: SheetContext, table: XmlElement, index: number): XlsxSheet {
  const sheet: XlsxSheet = {
    name: attr(table, ODF.table, 'name') ?? `Sheet${index + 1}`,
    partName: `content.xml#${index}`,
    state: 'visible',
    cells: [],
  };
  const columns: XlsxColumn[] = [];
  const rows: XlsxRow[] = [];
  const merges: string[] = [];
  /** Default cell style of each column, for cells with no style of their own. */
  const columnStyles: (string | undefined)[] = [];
  let col = 0;
  let row = 0;

  const readColumn = (c: XmlElement) => {
    const repeat = Number(attr(c, ODF.table, 'number-columns-repeated') ?? 1);
    const style = ctx.styles.get('table-column', attr(c, ODF.table, 'style-name'));
    const props = style && findChild(style.element, ODF.style, 'table-column-properties');
    const width = toPt(attr(props, ODF.style, 'column-width'));
    const hidden = attr(c, ODF.table, 'visibility') === 'collapse';
    const cellStyle = attr(c, ODF.table, 'default-cell-style-name');
    const end = Math.min(MAX_COLS, col + repeat) - 1;
    for (let i = col; i <= Math.min(end, col + MAX_REPEAT); i++) columnStyles[i] = cellStyle;
    if (width !== undefined || hidden) {
      const entry: XlsxColumn = { min: col, max: end };
      if (width !== undefined) entry.width = ptToChars(width);
      if (hidden) entry.hidden = true;
      columns.push(entry);
    }
    col = end + 1;
  };

  const readRow = (r: XmlElement) => {
    const repeat = Math.min(
      MAX_ROWS - row,
      Number(attr(r, ODF.table, 'number-rows-repeated') ?? 1),
    );
    const style = ctx.styles.get('table-row', attr(r, ODF.table, 'style-name'));
    const props = style && findChild(style.element, ODF.style, 'table-row-properties');
    const height = toPt(attr(props, ODF.style, 'row-height'));
    const custom = attr(props, ODF.style, 'use-optimal-row-height') === 'false';
    const hidden = attr(r, ODF.table, 'visibility') === 'collapse';
    const cells = childElements(r).filter(
      (c) => is(c, ODF.table, 'table-cell') || is(c, ODF.table, 'covered-table-cell'),
    );
    const hasContent = cells.some(
      (c) => childElements(c).length || attr(c, ODF.office, 'value-type'),
    );
    // Empty padding rows (often repeated to the end of the sheet) only move the row counter.
    const copies = hasContent || hidden || custom ? Math.min(repeat, MAX_REPEAT) : 0;
    for (let k = 0; k < copies; k++) {
      const y = row + k;
      if ((custom && height) || hidden) {
        const info: XlsxRow = { index: y };
        if (custom && height) info.height = Math.round(height * 100) / 100;
        if (hidden) info.hidden = true;
        rows.push(info);
      }
      let x = 0;
      for (const c of cells) {
        const across = Math.min(
          MAX_COLS - x,
          Number(attr(c, ODF.table, 'number-columns-repeated') ?? 1),
        );
        if (is(c, ODF.table, 'covered-table-cell')) {
          x += across;
          continue;
        }
        const formula = attr(c, ODF.table, 'formula');
        const value = cellValue(c);
        const styleName = attr(c, ODF.table, 'style-name') ?? columnStyles[x];
        const styleId = formatIndex(ctx, styleName);
        if (value !== null || formula || styleId) {
          for (let i = 0; i < Math.min(across, MAX_REPEAT); i++) {
            const cell: XlsxCell = {
              ref: formatCellRef({ row: y, col: x + i }),
              row: y,
              col: x + i,
              value,
            };
            if (formula) cell.formula = fromOpenFormula(formula);
            if (styleId) cell.style = styleId;
            sheet.cells.push(cell);
          }
        }
        const spanX = Number(attr(c, ODF.table, 'number-columns-spanned') ?? 1);
        const spanY = Number(attr(c, ODF.table, 'number-rows-spanned') ?? 1);
        if (k === 0 && (spanX > 1 || spanY > 1)) {
          merges.push(
            `${formatCellRef({ row: y, col: x })}:${formatCellRef({ row: y + spanY - 1, col: x + spanX - 1 })}`,
          );
        }
        x += across;
      }
    }
    row += repeat;
  };

  const walk = (node: XmlElement) => {
    for (const c of childElements(node)) {
      if (is(c, ODF.table, 'table-column')) readColumn(c);
      else if (is(c, ODF.table, 'table-row')) readRow(c);
      else if (
        is(c, ODF.table, 'table-columns') ||
        is(c, ODF.table, 'table-header-columns') ||
        is(c, ODF.table, 'table-column-group') ||
        is(c, ODF.table, 'table-rows') ||
        is(c, ODF.table, 'table-header-rows') ||
        is(c, ODF.table, 'table-row-group')
      ) {
        walk(c);
      }
    }
  };
  walk(table);
  if (columns.length) sheet.columns = columns;
  if (rows.length) sheet.rows = rows;
  if (merges.length) sheet.merges = merges;
  const tableStyle = ctx.styles.get('table', attr(table, ODF.table, 'style-name'));
  const tableProps = tableStyle && findChild(tableStyle.element, ODF.style, 'table-properties');
  if (attr(tableProps, ODF.table, 'display') === 'false') sheet.state = 'hidden';
  return sheet;
}

/** `$Sheet1.$A$1:.$B$2` → `Sheet1!$A$1:$B$2`. */
function rangeAddress(address: string): string {
  return fromOpenFormula(`[${address}]`);
}

/** Reads an .ods into the same model as an .xlsx, so Sheets opens both the same way. */
export function readOds(bytes: Uint8Array): XlsxWorkbook {
  const pkg = readOdfPackage(bytes, MIMETYPES.ods);
  const styles = new OdfStyles(pkg);
  const ctx: SheetContext = { styles, formats: [{}], formatIds: new Map() };
  const body = findChild(pkg.content, ODF.office, 'body');
  const spreadsheet = body && findChild(body, ODF.office, 'spreadsheet');
  const tables = spreadsheet
    ? childElements(spreadsheet).filter((t) => is(t, ODF.table, 'table'))
    : [];
  const sheets = tables.map((t, i) => readTable(ctx, t, i));
  const definedNames: XlsxDefinedName[] = [];
  const names = spreadsheet && findChild(spreadsheet, ODF.table, 'named-expressions');
  for (const n of names ? childElements(names) : []) {
    const name = attr(n, ODF.table, 'name');
    if (!name) continue;
    if (is(n, ODF.table, 'named-range')) {
      const address = attr(n, ODF.table, 'cell-range-address');
      if (address) definedNames.push({ name, formula: rangeAddress(address) });
    } else if (is(n, ODF.table, 'named-expression')) {
      const expression = attr(n, ODF.table, 'expression');
      if (expression) definedNames.push({ name, formula: fromOpenFormula(expression) });
    }
  }
  return {
    sheets,
    sharedStrings: [],
    coreProperties: readMeta(pkg.meta),
    formats: ctx.formats,
    definedNames,
  };
}
