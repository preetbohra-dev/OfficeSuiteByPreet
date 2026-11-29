import {
  el,
  parseCellRef,
  type CellInput,
  type CellValue,
  type ChildInput,
  type XlsxBorderSide,
  type XlsxCellFormat,
  type XlsxSheetInput,
  type XlsxWriteInput,
  type XmlElement,
} from '@workdeck/formats-ooxml';
import { toOpenFormula } from './ods-formula';
import { codeToDataStyle } from './ods-numfmt';
import { metaXml, MIMETYPES, ODF_XMLNS, writeOdfPackage } from './package';

const pt = (n: number) => `${Math.round(n * 100) / 100}pt`;
/** Excel column-width characters (Calibri 11: 7px each) to points. */
const charsToPt = (chars: number) => (chars * 7 * 3) / 4;

const BORDER_WIDTH: Partial<Record<XlsxBorderSide['style'], string>> = {
  medium: '1.5pt',
  thick: '2.5pt',
  mediumDashed: '1.5pt',
  mediumDashDot: '1.5pt',
  mediumDashDotDot: '1.5pt',
};
const BORDER_LINE: Partial<Record<XlsxBorderSide['style'], string>> = {
  dashed: 'dashed',
  mediumDashed: 'dashed',
  dashDot: 'dashed',
  mediumDashDot: 'dashed',
  slantDashDot: 'dashed',
  dotted: 'dotted',
  hair: 'dotted',
  dashDotDot: 'dotted',
  mediumDashDotDot: 'dotted',
  double: 'double',
};

const border = (side: XlsxBorderSide | undefined) =>
  side
    ? `${BORDER_WIDTH[side.style] ?? (side.style === 'double' ? '2pt' : '0.75pt')} ${BORDER_LINE[side.style] ?? 'solid'} ${side.color ?? '#000000'}`
    : undefined;

const H_ALIGN: Record<string, string> = {
  left: 'start',
  center: 'center',
  right: 'end',
  justify: 'justify',
};
const V_ALIGN: Record<string, string> = { top: 'top', center: 'middle', bottom: 'bottom' };

function cellStyle(f: XlsxCellFormat, name: string, dataStyle: string | undefined): XmlElement {
  const a = f.alignment ?? {};
  const b = f.border ?? {};
  return el(
    'style:style',
    {
      'style:name': name,
      'style:family': 'table-cell',
      'style:parent-style-name': 'Default',
      'style:data-style-name': dataStyle,
    },
    el('style:table-cell-properties', {
      'fo:background-color': f.fill,
      'fo:border-left': border(b.left),
      'fo:border-right': border(b.right),
      'fo:border-top': border(b.top),
      'fo:border-bottom': border(b.bottom),
      'style:vertical-align': a.vertical ? V_ALIGN[a.vertical] : undefined,
      'fo:wrap-option': a.wrapText ? 'wrap' : undefined,
    }),
    (a.horizontal && H_ALIGN[a.horizontal]) || a.indent
      ? el('style:paragraph-properties', {
          'fo:text-align': a.horizontal ? H_ALIGN[a.horizontal] : undefined,
          'fo:margin-left': a.indent ? pt(a.indent * 10) : undefined,
        })
      : undefined,
    f.font &&
      el('style:text-properties', {
        'style:font-name': f.font.name,
        'fo:font-size': f.font.size ? pt(f.font.size) : undefined,
        'fo:font-weight': f.font.bold ? 'bold' : undefined,
        'fo:font-style': f.font.italic ? 'italic' : undefined,
        'style:text-underline-style': f.font.underline ? 'solid' : undefined,
        'style:text-underline-width': f.font.underline ? 'auto' : undefined,
        'style:text-underline-color': f.font.underline ? 'font-color' : undefined,
        'style:text-line-through-style': f.font.strike ? 'solid' : undefined,
        'fo:color': f.font.color,
      }),
  );
}

function valueAttrs(value: CellValue | undefined): Record<string, string | undefined> {
  if (value === null || value === undefined) return {};
  if (typeof value === 'number')
    return { 'office:value-type': 'float', 'office:value': String(value) };
  if (typeof value === 'boolean')
    return { 'office:value-type': 'boolean', 'office:boolean-value': String(value) };
  if (typeof value === 'object') return {}; // errors are recalculated from the formula
  return { 'office:value-type': 'string' };
}

function textOf(value: CellValue | undefined): ChildInput {
  if (value === null || value === undefined || typeof value === 'object') return undefined;
  const text = typeof value === 'boolean' ? (value ? 'TRUE' : 'FALSE') : String(value);
  return text.split('\n').map((line) => el('text:p', {}, line));
}

interface Merge {
  rows: number;
  cols: number;
}

function sheetXml(
  sheet: XlsxSheetInput,
  index: number,
  styleName: (i: number | undefined) => string | undefined,
  columns: AutoNames,
  rows: AutoNames,
): XmlElement {
  const merges = new Map<string, Merge>();
  const covered = new Set<string>();
  for (const range of sheet.merges ?? []) {
    const [a, b] = range.split(':');
    const start = a ? parseCellRef(a) : undefined;
    const end = b ? parseCellRef(b) : start;
    if (!start || !end) continue;
    merges.set(`${start.row},${start.col}`, {
      rows: end.row - start.row + 1,
      cols: end.col - start.col + 1,
    });
    for (let r = start.row; r <= end.row; r++)
      for (let c = start.col; c <= end.col; c++)
        if (r !== start.row || c !== start.col) covered.add(`${r},${c}`);
  }
  let width = Math.max(1, ...sheet.rows.map((r) => r?.length ?? 0));
  for (const c of sheet.columns ?? []) width = Math.max(width, c.max + 1);
  for (const key of covered) width = Math.max(width, Number(key.split(',')[1]) + 1);
  const rowInfo = new Map((sheet.rowInfo ?? []).map((r) => [r.index, r]));
  let height = sheet.rows.length;
  for (const r of rowInfo.keys()) height = Math.max(height, r + 1);
  for (const key of covered) height = Math.max(height, Number(key.split(',')[0]) + 1);

  const columnEls: XmlElement[] = [];
  for (let c = 0; c < width; c++) {
    const info = sheet.columns?.find((x) => c >= x.min && c <= x.max);
    const w = charsToPt(info?.width ?? 8.43);
    columnEls.push(
      el('table:table-column', {
        // Only set widths are written; other columns take the reader's default.
        'table:style-name':
          info?.width === undefined
            ? undefined
            : columns.name(pt(w), (n) =>
                el(
                  'style:style',
                  { 'style:name': n, 'style:family': 'table-column' },
                  el('style:table-column-properties', { 'style:column-width': pt(w) }),
                ),
              ),
        'table:visibility': info?.hidden ? 'collapse' : undefined,
        'table:default-cell-style-name': styleName(info?.style) ?? 'Default',
      }),
    );
  }

  const rowEls: XmlElement[] = [];
  for (let r = 0; r < height; r++) {
    const cells = sheet.rows[r] ?? [];
    const info = rowInfo.get(r);
    const children: XmlElement[] = [];
    let empty = 0;
    const flushEmpty = () => {
      if (empty)
        children.push(
          el('table:table-cell', {
            'table:number-columns-repeated': empty > 1 ? empty : undefined,
          }),
        );
      empty = 0;
    };
    for (let c = 0; c < width; c++) {
      const key = `${r},${c}`;
      if (covered.has(key)) {
        flushEmpty();
        children.push(el('table:covered-table-cell'));
        continue;
      }
      const input: CellInput = cells[c];
      const merge = merges.get(key);
      if ((input === undefined || input === null) && !merge) {
        empty++;
        continue;
      }
      flushEmpty();
      const obj =
        typeof input === 'object' && input !== null && !('error' in input) ? input : undefined;
      const value = obj ? obj.value : (input as CellValue | undefined);
      const formula = obj?.formula;
      children.push(
        el(
          'table:table-cell',
          {
            'table:style-name': styleName(obj?.style),
            'table:formula': formula !== undefined ? toOpenFormula(formula) : undefined,
            ...valueAttrs(value),
            'table:number-columns-spanned': merge && merge.cols > 1 ? merge.cols : undefined,
            'table:number-rows-spanned': merge && merge.rows > 1 ? merge.rows : undefined,
          },
          textOf(value),
        ),
      );
    }
    flushEmpty();
    rowEls.push(
      el(
        'table:table-row',
        {
          'table:style-name':
            info?.height !== undefined
              ? rows.name(info.height, (n) =>
                  el(
                    'style:style',
                    { 'style:name': n, 'style:family': 'table-row' },
                    el('style:table-row-properties', {
                      'style:row-height': pt(info.height!),
                      'style:use-optimal-row-height': 'false',
                    }),
                  ),
                )
              : undefined,
          'table:visibility': info?.hidden ? 'collapse' : undefined,
          'table:default-cell-style-name': styleName(info?.style),
        },
        children,
      ),
    );
  }
  if (!rowEls.length) rowEls.push(el('table:table-row', {}, el('table:table-cell')));
  return el(
    'table:table',
    {
      'table:name': sheet.name,
      'table:style-name': sheet.state && sheet.state !== 'visible' ? 'ta_hidden' : 'ta1',
    },
    columnEls,
    rowEls,
  );
}

class AutoNames {
  readonly elements: XmlElement[] = [];
  private readonly names = new Map<string, string>();
  constructor(private readonly prefix: string) {}
  name(key: unknown, build: (name: string) => XmlElement): string {
    const k = JSON.stringify(key);
    let n = this.names.get(k);
    if (!n) {
      n = `${this.prefix}${this.names.size + 1}`;
      this.names.set(k, n);
      this.elements.push(build(n));
    }
    return n;
  }
}

/** `Sheet1!$A$1:$B$2` → `$Sheet1.$A$1:.$B$2`, or undefined when it is not a plain range. */
function rangeAddress(formula: string): string | undefined {
  const m = /^(?:('(?:[^']|'')+'|[^!]+)!)?(\$?[A-Z]{1,3}\$?\d+)(?::(\$?[A-Z]{1,3}\$?\d+))?$/i.exec(
    formula.replace(/^=/, '').trim(),
  );
  if (!m) return undefined;
  const sheet = m[1] ? `$${m[1]}` : '';
  return `${sheet}.${m[2]}${m[3] ? `:.${m[3]}` : ''}`;
}

/** Writes the workbook model Sheets builds as an OpenDocument spreadsheet. */
export function writeOds(input: XlsxWriteInput): Uint8Array {
  const formats = input.formats ?? [{}];
  const dataStyles: XmlElement[] = [];
  const cellStyles: XmlElement[] = [];
  const names = formats.map((f, i) => {
    if (i === 0 || !Object.keys(f).length) return undefined;
    const data = codeToDataStyle(f.numFmt, `N${i}`);
    if (data) dataStyles.push(data);
    cellStyles.push(cellStyle(f, `ce${i}`, data ? `N${i}` : undefined));
    return `ce${i}`;
  });
  const styleName = (i: number | undefined) => (i ? names[i] : undefined);
  const columns = new AutoNames('co');
  const rows = new AutoNames('ro');
  const tables = input.sheets.map((s, i) => sheetXml(s, i, styleName, columns, rows));
  const fonts = new Set<string>(['Calibri']);
  for (const f of formats) if (f.font?.name) fonts.add(f.font.name);

  const namedExpressions = (input.definedNames ?? [])
    .filter((n) => !n.name.startsWith('_xlnm.'))
    .map((n) => {
      const range = rangeAddress(n.formula);
      return range
        ? el('table:named-range', {
            'table:name': n.name,
            'table:cell-range-address': range,
            'table:base-cell-address': range.split(':')[0],
          })
        : el('table:named-expression', {
            'table:name': n.name,
            'table:expression': toOpenFormula(n.formula),
            'table:base-cell-address': '$Sheet1.$A$1',
          });
    });

  const fontDecls = el(
    'office:font-face-decls',
    {},
    [...fonts].map((f) =>
      el('style:font-face', { 'style:name': f, 'svg:font-family': `'${f.replace(/'/g, '')}'` }),
    ),
  );
  const content = el(
    'office:document-content',
    { ...ODF_XMLNS, 'office:version': '1.3' },
    fontDecls,
    el(
      'office:automatic-styles',
      {},
      el(
        'style:style',
        { 'style:name': 'ta1', 'style:family': 'table', 'style:master-page-name': 'Default' },
        el('style:table-properties', { 'table:display': 'true' }),
      ),
      el(
        'style:style',
        { 'style:name': 'ta_hidden', 'style:family': 'table', 'style:master-page-name': 'Default' },
        el('style:table-properties', { 'table:display': 'false' }),
      ),
      columns.elements,
      rows.elements,
      dataStyles,
      cellStyles,
    ),
    el(
      'office:body',
      {},
      el(
        'office:spreadsheet',
        {},
        tables,
        namedExpressions.length > 0 && el('table:named-expressions', {}, namedExpressions),
      ),
    ),
  );
  const styles = el(
    'office:document-styles',
    { ...ODF_XMLNS, 'office:version': '1.3' },
    fontDecls,
    el(
      'office:styles',
      {},
      el(
        'style:default-style',
        { 'style:family': 'table-cell' },
        el('style:text-properties', { 'style:font-name': 'Calibri', 'fo:font-size': '11pt' }),
      ),
      el('style:style', { 'style:name': 'Default', 'style:family': 'table-cell' }),
    ),
    el('office:automatic-styles', {}, el('style:page-layout', { 'style:name': 'pm1' })),
    el(
      'office:master-styles',
      {},
      el('style:master-page', { 'style:name': 'Default', 'style:page-layout-name': 'pm1' }),
    ),
  );
  return writeOdfPackage(MIMETYPES.ods, {
    content,
    styles,
    meta: metaXml(input.coreProperties ?? {}),
  });
}
