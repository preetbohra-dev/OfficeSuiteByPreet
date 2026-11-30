import { CommandRegistry, type Command } from '@workdeck/core';
import { isFullCols, isFullRows, rangeArea, type CellRange } from '../model/address';
import { COLOR_SCALES } from '../model/conditional';
import { dataBottom, setAutoFilter, sortRange, computeFilterHidden } from '../model/data';
import type { BorderPreset } from '../model/document';
import { currentRegion } from '../model/navigation';
import { buildFormat, FORMAT_PRESETS } from '../model/numberFormat';
import type { ChartType } from '../model/sheet';
import type { HAlign, VAlign } from '../model/style';
import type { SheetController } from './controller';

/** Dialogs and popups the commands can open. */
export type DialogRequest =
  | { kind: 'formatCells'; tab?: string }
  | { kind: 'sort'; range: CellRange }
  | { kind: 'find'; replace: boolean }
  | { kind: 'goto' }
  | { kind: 'names' }
  | { kind: 'cond'; rule: 'gt' | 'lt' | 'between' | 'eq' | 'containsText' | 'duplicate' }
  | { kind: 'shift'; mode: 'insert' | 'delete' }
  | { kind: 'size'; axis: 'row' | 'col' }
  | { kind: 'function' }
  | { kind: 'macros'; recorded?: string }
  | { kind: 'message'; title: string; message: string };

export interface AppCtx {
  ctrl: SheetController;
  open(dialog: DialogRequest): void;
  save(saveAs: boolean, format?: string): void;
  print(): void;
  openBackstage(page?: string): void;
  openPalette(): void;
  /** Clipboard through the async API (ribbon/menu); keyboard uses native events. */
  copyToSystem(cut: boolean): void;
  pasteFromSystem(mode?: 'all' | 'values' | 'formulas' | 'formats' | 'transpose'): void;
  autofit(axis: 'row' | 'col'): void;
  focusGrid(): void;
  /** Runs another registry command. */
  run(id: string): void;
  /** Whether the app keeps a macro library. */
  hasMacros: boolean;
  /** The Macro Recorder: on while recording edits as macro code. */
  recording: boolean;
  toggleRecording(): void;
}

const notEditing = (ctx: AppCtx) => !ctx.ctrl.isEditing;

/** Region to sort/filter: the selection, or the data around the active cell. */
export function dataRange(ctrl: SheetController): CellRange {
  const r = ctrl.activeRange;
  if (rangeArea(r) > 1 && !isFullRows(r) && !isFullCols(r)) return r;
  if (isFullCols(r) || isFullRows(r)) return ctrl.doc.clipToUsed(ctrl.sheet, r) ?? r;
  return currentRegion(ctrl.sheet, ctrl.sel.active);
}

function looksLikeHeader(ctrl: SheetController, range: CellRange): boolean {
  const s = ctrl.sheet;
  let text = 0;
  let below = 0;
  for (let c = range.left; c <= range.right; c++) {
    if (typeof ctrl.doc.getValue(s, range.top, c) === 'string') text++;
    if (typeof ctrl.doc.getValue(s, range.top + 1, c) !== 'string') below++;
  }
  return text > 0 && below > 0;
}

export function buildRegistry(): CommandRegistry<AppCtx> {
  const reg = new CommandRegistry<AppCtx>();
  const cmd = (
    id: string,
    label: string,
    run: (ctx: AppCtx) => void,
    extra: Partial<Command<AppCtx>> = {},
  ) => reg.register({ id, label, run, isEnabled: notEditing, ...extra });

  // File
  cmd('file.save', 'Save', (c) => c.save(false), { shortcut: 'Mod+S', isEnabled: () => true });
  cmd('file.saveAs', 'Save As', (c) => c.save(true), { shortcut: 'F12', isEnabled: () => true });
  cmd('file.saveCsv', 'Save as CSV', (c) => c.save(true, 'csv'));
  cmd('file.print', 'Print', (c) => c.print(), { shortcut: 'Mod+P' });
  cmd('app.file', 'File', (c) => c.openBackstage());
  cmd('app.search', 'Search Commands', (c) => c.openPalette(), {
    shortcut: 'Alt+Q',
    isEnabled: () => true,
  });

  // Edit
  cmd('edit.undo', 'Undo', (c) => c.ctrl.undo(), {
    shortcut: 'Mod+Z',
    isEnabled: (c) => !c.ctrl.isEditing && c.ctrl.doc.undo.canUndo,
  });
  cmd('edit.redo', 'Redo', (c) => c.ctrl.redo(), {
    shortcut: 'Mod+Y',
    isEnabled: (c) => !c.ctrl.isEditing && c.ctrl.doc.undo.canRedo,
  });
  cmd('edit.cut', 'Cut', (c) => c.copyToSystem(true), { shortcut: 'Mod+X' });
  cmd('edit.copy', 'Copy', (c) => c.copyToSystem(false), { shortcut: 'Mod+C' });
  cmd('edit.paste', 'Paste', (c) => c.pasteFromSystem('all'), { shortcut: 'Mod+V' });
  cmd('edit.pasteValues', 'Paste Values', (c) => c.pasteFromSystem('values'), {
    shortcut: 'Mod+Shift+V',
  });
  cmd('edit.pasteFormulas', 'Paste Formulas', (c) => c.pasteFromSystem('formulas'));
  cmd('edit.pasteFormats', 'Paste Formatting', (c) => c.pasteFromSystem('formats'));
  cmd('edit.pasteTranspose', 'Paste Transpose', (c) => c.pasteFromSystem('transpose'));
  cmd('edit.formatPainter', 'Format Painter', (c) => c.ctrl.startPainter(), {
    isChecked: (c) => !!c.ctrl.painter,
  });
  cmd('edit.selectAll', 'Select All', (c) => c.ctrl.selectAll(), { shortcut: 'Mod+A' });
  cmd('edit.find', 'Find', (c) => c.open({ kind: 'find', replace: false }), { shortcut: 'Mod+F' });
  cmd('edit.replace', 'Replace', (c) => c.open({ kind: 'find', replace: true }), {
    shortcut: 'Mod+H',
  });
  cmd('edit.goto', 'Go To', (c) => c.open({ kind: 'goto' }), { shortcut: 'Mod+G' });
  cmd('edit.goto2', 'Go To (F5)', (c) => c.open({ kind: 'goto' }), { shortcut: 'F5' });
  cmd('edit.clearAll', 'Clear All', (c) => c.ctrl.clear('all'));
  cmd('edit.clearFormats', 'Clear Formats', (c) => c.ctrl.clear('formats'));
  // The grid handles Delete itself; the shortcut also covers focus on the ribbon or tabs.
  cmd('edit.clearContents', 'Clear Contents', (c) => c.ctrl.clear('contents'), {
    shortcut: 'Delete',
    keywords: ['delete', 'erase'],
  });
  cmd('edit.fillDown', 'Fill Down', (c) => c.ctrl.fill('down'), { shortcut: 'Mod+D' });
  cmd('edit.fillRight', 'Fill Right', (c) => c.ctrl.fill('right'), { shortcut: 'Mod+R' });
  cmd('edit.fillUp', 'Fill Up', (c) => c.ctrl.fill('up'));
  cmd('edit.fillLeft', 'Fill Left', (c) => c.ctrl.fill('left'));
  cmd('edit.date', 'Insert Current Date', (c) => c.ctrl.insertNow('date'), { shortcut: 'Mod+;' });
  cmd('edit.time', 'Insert Current Time', (c) => c.ctrl.insertNow('time'), {
    shortcut: 'Mod+Shift+:',
  });

  // Font
  const toggle = (
    id: string,
    label: string,
    key: 'bold' | 'italic' | 'underline' | 'strike' | 'wrap',
    shortcut?: string,
  ) =>
    cmd(id, label, (c) => c.ctrl.toggleStyle(key), {
      shortcut,
      isChecked: (c) => !!c.ctrl.activeStyle[key],
    });
  toggle('format.bold', 'Bold', 'bold', 'Mod+B');
  toggle('format.italic', 'Italic', 'italic', 'Mod+I');
  toggle('format.underline', 'Underline', 'underline', 'Mod+U');
  toggle('format.strike', 'Strikethrough', 'strike', 'Mod+5');
  // Wrapping fits the rows to their text, as one undo step.
  cmd(
    'format.wrap',
    'Wrap Text',
    (c) =>
      c.ctrl.doc.transact('Wrap Text', () => {
        c.ctrl.toggleStyle('wrap');
        c.autofit('row');
      }),
    { isChecked: (c) => !!c.ctrl.activeStyle.wrap },
  );
  cmd('format.grow', 'Increase Font Size', (c) => c.ctrl.changeFontSize(1), {
    shortcut: 'Mod+Shift+>',
  });
  cmd('format.shrink', 'Decrease Font Size', (c) => c.ctrl.changeFontSize(-1), {
    shortcut: 'Mod+Shift+<',
  });
  cmd('format.cells', 'Format Cells…', (c) => c.open({ kind: 'formatCells' }), {
    shortcut: 'Mod+1',
    keywords: ['number format', 'dialog'],
  });
  cmd('format.fontDialog', 'Font Settings…', (c) => c.open({ kind: 'formatCells', tab: 'font' }));
  cmd('format.alignDialog', 'Alignment Settings…', (c) =>
    c.open({ kind: 'formatCells', tab: 'alignment' }),
  );
  cmd('format.numberDialog', 'Number Format…', (c) =>
    c.open({ kind: 'formatCells', tab: 'number' }),
  );

  const align = (v: HAlign, label: string) =>
    cmd(
      `format.align.${v}`,
      label,
      (c) => c.ctrl.applyStyle({ hAlign: c.ctrl.activeStyle.hAlign === v ? null : v }),
      {
        isChecked: (c) => c.ctrl.activeStyle.hAlign === v,
      },
    );
  align('left', 'Align Left');
  align('center', 'Center');
  align('right', 'Align Right');
  const valign = (v: VAlign, label: string) =>
    cmd(
      `format.valign.${v}`,
      label,
      (c) => c.ctrl.applyStyle({ vAlign: v === 'bottom' ? null : v }),
      {
        isChecked: (c) => (c.ctrl.activeStyle.vAlign ?? 'bottom') === v,
      },
    );
  valign('top', 'Top Align');
  valign('middle', 'Middle Align');
  valign('bottom', 'Bottom Align');
  cmd('format.indent', 'Increase Indent', (c) =>
    c.ctrl.applyStyle({ indent: (c.ctrl.activeStyle.indent ?? 0) + 1 }),
  );
  cmd('format.outdent', 'Decrease Indent', (c) =>
    c.ctrl.applyStyle({ indent: Math.max(0, (c.ctrl.activeStyle.indent ?? 0) - 1) || null }),
  );
  cmd('format.mergeCenter', 'Merge & Center', (c) => c.ctrl.merge('center'), {
    isChecked: (c) =>
      !!c.ctrl.doc.mergeAt(c.ctrl.sheet, c.ctrl.sel.active.row, c.ctrl.sel.active.col),
  });
  cmd('format.mergeAcross', 'Merge Across', (c) => c.ctrl.merge('across'));
  cmd('format.merge', 'Merge Cells', (c) => c.ctrl.merge('merge'));
  cmd('format.unmerge', 'Unmerge Cells', (c) => c.ctrl.merge('unmerge'));

  // Number formats
  const numFmt = (id: string, label: string, fmt: string, shortcut?: string) =>
    cmd(
      `number.${id}`,
      label,
      (c) => c.ctrl.applyStyle({ numFmt: fmt === 'General' ? null : fmt }),
      { shortcut },
    );
  numFmt('general', 'General', 'General');
  numFmt('number', 'Number', FORMAT_PRESETS.number);
  numFmt('currency', 'Currency', FORMAT_PRESETS.currency);
  numFmt('accounting', 'Accounting Number Format', FORMAT_PRESETS.accounting);
  numFmt('shortDate', 'Short Date', FORMAT_PRESETS.shortDate);
  numFmt('longDate', 'Long Date', FORMAT_PRESETS.longDate);
  numFmt('time', 'Time', FORMAT_PRESETS.time);
  numFmt('percentage', 'Percentage', FORMAT_PRESETS.percentage);
  numFmt('percent', 'Percent Style', '0%', 'Mod+Shift+%');
  numFmt('fraction', 'Fraction', FORMAT_PRESETS.fraction);
  numFmt('scientific', 'Scientific', FORMAT_PRESETS.scientific);
  numFmt('text', 'Text', FORMAT_PRESETS.text);
  numFmt('comma', 'Comma Style', buildFormat('number', { thousands: true, decimals: 2 }));
  cmd('number.increaseDecimal', 'Increase Decimal', (c) => c.ctrl.adjustDecimals(1));
  cmd('number.decreaseDecimal', 'Decrease Decimal', (c) => c.ctrl.adjustDecimals(-1));

  // Borders
  const borders: [BorderPreset, string][] = [
    ['bottom', 'Bottom Border'],
    ['top', 'Top Border'],
    ['left', 'Left Border'],
    ['right', 'Right Border'],
    ['none', 'No Border'],
    ['all', 'All Borders'],
    ['outside', 'Outside Borders'],
    ['thickOutside', 'Thick Outside Borders'],
    ['bottomDouble', 'Bottom Double Border'],
    ['bottomThick', 'Thick Bottom Border'],
    ['topBottom', 'Top and Bottom Border'],
  ];
  for (const [p, label] of borders)
    cmd(`border.${p}`, label, (c) => c.ctrl.doc.applyBorders(c.ctrl.sheet, c.ctrl.sel.ranges, p));

  // Conditional formatting
  cmd('cf.gt', 'Greater Than…', (c) => c.open({ kind: 'cond', rule: 'gt' }));
  cmd('cf.lt', 'Less Than…', (c) => c.open({ kind: 'cond', rule: 'lt' }));
  cmd('cf.between', 'Between…', (c) => c.open({ kind: 'cond', rule: 'between' }));
  cmd('cf.eq', 'Equal To…', (c) => c.open({ kind: 'cond', rule: 'eq' }));
  cmd('cf.text', 'Text that Contains…', (c) => c.open({ kind: 'cond', rule: 'containsText' }));
  cmd('cf.duplicate', 'Duplicate Values…', (c) => c.open({ kind: 'cond', rule: 'duplicate' }));
  for (const scale of COLOR_SCALES) {
    cmd(`cf.scale.${scale.id}`, `${scale.label} Color Scale`, (c) => {
      const s = c.ctrl.sheet;
      const rule = {
        id: c.ctrl.doc.nextId('cf'),
        ranges: c.ctrl.sel.ranges.map((r) => ({ ...r })),
        type: 'colorScale' as const,
        colors: scale.colors,
      };
      c.ctrl.doc.transact('Color Scale', () =>
        c.ctrl.doc.setSheetProp(s, 'condFormats', [...s.condFormats, rule]),
      );
    });
  }
  cmd('cf.clearSelection', 'Clear Rules from Selected Cells', (c) => {
    const s = c.ctrl.sheet;
    const sel = c.ctrl.sel.ranges;
    const keep = s.condFormats.filter(
      (r) =>
        !r.ranges.some((x) =>
          sel.some(
            (y) => x.left <= y.right && y.left <= x.right && x.top <= y.bottom && y.top <= x.bottom,
          ),
        ),
    );
    c.ctrl.doc.transact('Clear Rules', () => c.ctrl.doc.setSheetProp(s, 'condFormats', keep));
  });
  cmd('cf.clearSheet', 'Clear Rules from Entire Sheet', (c) =>
    c.ctrl.doc.transact('Clear Rules', () =>
      c.ctrl.doc.setSheetProp(c.ctrl.sheet, 'condFormats', []),
    ),
  );

  // Cells
  cmd(
    'cells.insertDialog',
    'Insert Cells…',
    (c) => {
      const r = c.ctrl.activeRange;
      if (isFullRows(r)) c.ctrl.insert('rows');
      else if (isFullCols(r)) c.ctrl.insert('cols');
      else c.open({ kind: 'shift', mode: 'insert' });
    },
    { shortcut: 'Mod+Shift+Plus' },
  );
  cmd(
    'cells.deleteDialog',
    'Delete Cells…',
    (c) => {
      const r = c.ctrl.activeRange;
      if (isFullRows(r)) c.ctrl.remove('rows');
      else if (isFullCols(r)) c.ctrl.remove('cols');
      else c.open({ kind: 'shift', mode: 'delete' });
    },
    { shortcut: 'Mod+-' },
  );
  cmd('cells.insertRows', 'Insert Sheet Rows', (c) => c.ctrl.insert('rows'));
  cmd('cells.insertCols', 'Insert Sheet Columns', (c) => c.ctrl.insert('cols'));
  cmd('cells.deleteRows', 'Delete Sheet Rows', (c) => c.ctrl.remove('rows'));
  cmd('cells.deleteCols', 'Delete Sheet Columns', (c) => c.ctrl.remove('cols'));
  cmd('cells.rowHeight', 'Row Height…', (c) => c.open({ kind: 'size', axis: 'row' }));
  cmd('cells.colWidth', 'Column Width…', (c) => c.open({ kind: 'size', axis: 'col' }));
  cmd('cells.autofitRow', 'AutoFit Row Height', (c) => c.autofit('row'));
  cmd('cells.autofitCol', 'AutoFit Column Width', (c) => c.autofit('col'));
  cmd('cells.hideRows', 'Hide Rows', (c) => c.ctrl.setHidden('row', true), { shortcut: 'Mod+9' });
  cmd('cells.unhideRows', 'Unhide Rows', (c) => c.ctrl.setHidden('row', false));
  cmd('cells.hideCols', 'Hide Columns', (c) => c.ctrl.setHidden('col', true), {
    shortcut: 'Mod+0',
  });
  cmd('cells.unhideCols', 'Unhide Columns', (c) => c.ctrl.setHidden('col', false));
  cmd(
    'sheet.insert',
    'Insert Sheet',
    (c) =>
      c.ctrl.setSheet(
        c.ctrl.doc.addSheet(undefined, c.ctrl.doc.sheets.indexOf(c.ctrl.sheet) + 1).id,
      ),
    { shortcut: 'Shift+F11' },
  );
  cmd(
    'sheet.next',
    'Next Sheet',
    (c) => {
      const i = c.ctrl.doc.sheets.indexOf(c.ctrl.sheet);
      const s = c.ctrl.doc.sheets[i + 1];
      if (s) c.ctrl.setSheet(s.id);
    },
    { shortcut: 'Mod+PageDown' },
  );
  cmd(
    'sheet.prev',
    'Previous Sheet',
    (c) => {
      const i = c.ctrl.doc.sheets.indexOf(c.ctrl.sheet);
      const s = c.ctrl.doc.sheets[i - 1];
      if (s) c.ctrl.setSheet(s.id);
    },
    { shortcut: 'Mod+PageUp' },
  );

  // Formulas
  const auto = (fn: string, label: string, shortcut?: string) =>
    cmd(`formula.autosum.${fn.toLowerCase()}`, label, (c) => c.ctrl.autoSum(fn), {
      shortcut,
      keywords: ['autosum', 'total'],
    });
  auto('SUM', 'AutoSum', 'Alt+=');
  auto('AVERAGE', 'Average');
  auto('COUNT', 'Count Numbers');
  auto('MAX', 'Max');
  auto('MIN', 'Min');
  cmd('formula.insert', 'Insert Function…', (c) => c.open({ kind: 'function' }), {
    shortcut: 'Shift+F3',
    isEnabled: () => true,
  });
  cmd('formula.names', 'Name Manager', (c) => c.open({ kind: 'names' }), { shortcut: 'Mod+F3' });
  cmd('view.macros', 'View Macros', (c) => c.open({ kind: 'macros' }), {
    shortcut: 'Alt+F8',
    keywords: ['macro', 'script', 'automate', 'vba'],
    isEnabled: (c) => c.hasMacros && notEditing(c),
  });
  cmd('view.recordMacro', 'Record Macro', (c) => c.toggleRecording(), {
    keywords: ['macro recorder', 'automate'],
    isEnabled: (c) => c.hasMacros && notEditing(c),
    isChecked: (c) => c.recording,
  });
  cmd('formula.calcAuto', 'Automatic', (c) => c.ctrl.doc.setCalcMode('automatic'), {
    isChecked: (c) => c.ctrl.doc.calcMode === 'automatic',
  });
  cmd('formula.calcManual', 'Manual', (c) => c.ctrl.doc.setCalcMode('manual'), {
    isChecked: (c) => c.ctrl.doc.calcMode === 'manual',
  });
  cmd('formula.calcNow', 'Calculate Now', (c) => c.ctrl.doc.calculate(true), { shortcut: 'F9' });
  cmd('formula.calcSheet', 'Calculate Sheet', (c) => c.ctrl.doc.calculate(), {
    shortcut: 'Shift+F9',
  });

  // Data
  const sortCmd = (descending: boolean) => (c: AppCtx) => {
    const range = dataRange(c.ctrl);
    const col = Math.min(Math.max(c.ctrl.sel.active.col, range.left), range.right);
    sortRange(
      c.ctrl.doc,
      c.ctrl.sheet,
      range,
      [{ col, descending }],
      looksLikeHeader(c.ctrl, range),
    );
  };
  cmd('data.sortAsc', 'Sort A to Z', sortCmd(false), { keywords: ['ascending'] });
  cmd('data.sortDesc', 'Sort Z to A', sortCmd(true), { keywords: ['descending'] });
  cmd('data.sort', 'Custom Sort…', (c) => c.open({ kind: 'sort', range: dataRange(c.ctrl) }));
  cmd(
    'data.filter',
    'Filter',
    (c) => {
      const s = c.ctrl.sheet;
      if (s.filter) {
        setAutoFilter(c.ctrl.doc, s, undefined);
        return;
      }
      const r = dataRange(c.ctrl);
      const range = { ...r, bottom: Math.max(r.bottom, dataBottom(s, r)) };
      setAutoFilter(c.ctrl.doc, s, { range, columns: {} });
    },
    { shortcut: 'Mod+Shift+L', isChecked: (c) => !!c.ctrl.sheet.filter, keywords: ['autofilter'] },
  );
  cmd(
    'data.clearFilter',
    'Clear Filter',
    (c) => {
      const s = c.ctrl.sheet;
      if (s.filter) setAutoFilter(c.ctrl.doc, s, { range: s.filter.range, columns: {} });
    },
    {
      isEnabled: (c) =>
        !c.ctrl.isEditing &&
        !!c.ctrl.sheet.filter &&
        Object.keys(c.ctrl.sheet.filter.columns).length > 0,
    },
  );
  cmd(
    'data.reapply',
    'Reapply',
    (c) => {
      const s = c.ctrl.sheet;
      if (!s.filter) return;
      const range = { ...s.filter.range, bottom: dataBottom(s, s.filter.range) };
      c.ctrl.doc.transact('Reapply', () => {
        c.ctrl.doc.setSheetProp(s, 'filter', { ...s.filter!, range });
        c.ctrl.doc.setSheetProp(
          s,
          'filterHidden',
          computeFilterHidden(c.ctrl.doc, s, { ...s.filter!, range }),
        );
      });
    },
    { isEnabled: (c) => !c.ctrl.isEditing && !!c.ctrl.sheet.filter },
  );

  // Insert
  const chart = (type: ChartType, label: string) =>
    cmd(
      `insert.chart.${type}`,
      label,
      (c) => {
        const ctrl = c.ctrl;
        const s = ctrl.sheet;
        const source = dataRange(ctrl);
        if (!s.cells.size) {
          c.open({
            kind: 'message',
            title: 'Insert Chart',
            message: 'Select the data you want to chart first.',
          });
          return;
        }
        const x = s.cols.offset(source.right + 1) + 16;
        const y = s.rows.offset(source.top);
        const model = { id: ctrl.doc.nextId('chart'), type, source, x, y, width: 420, height: 260 };
        ctrl.doc.transact('Insert Chart', () =>
          ctrl.doc.setSheetProp(s, 'charts', [...s.charts, model]),
        );
        ctrl.selectedChart = model.id;
        ctrl.emit();
      },
      { keywords: ['chart', 'graph'] },
    );
  chart('column', 'Column Chart');
  chart('bar', 'Bar Chart');
  chart('line', 'Line Chart');
  chart('pie', 'Pie Chart');
  chart('scatter', 'Scatter Chart');
  chart('area', 'Area Chart');

  // View
  cmd('view.freezePanes', 'Freeze Panes', (c) => c.ctrl.freeze('panes'), {
    isChecked: (c) => !!(c.ctrl.sheet.freeze.rows || c.ctrl.sheet.freeze.cols),
  });
  cmd('view.freezeRow', 'Freeze Top Row', (c) => c.ctrl.freeze('row'));
  cmd('view.freezeCol', 'Freeze First Column', (c) => c.ctrl.freeze('col'));
  cmd('view.unfreeze', 'Unfreeze Panes', (c) => c.ctrl.freeze('none'));
  cmd(
    'view.gridlines',
    'Gridlines',
    (c) =>
      c.ctrl.doc.transact('Gridlines', () =>
        c.ctrl.doc.setSheetProp(c.ctrl.sheet, 'showGridlines', !c.ctrl.sheet.showGridlines),
      ),
    {
      isChecked: (c) => c.ctrl.sheet.showGridlines,
    },
  );
  cmd(
    'view.headings',
    'Headings',
    (c) =>
      c.ctrl.doc.transact('Headings', () =>
        c.ctrl.doc.setSheetProp(c.ctrl.sheet, 'showHeadings', !c.ctrl.sheet.showHeadings),
      ),
    {
      isChecked: (c) => c.ctrl.sheet.showHeadings,
    },
  );
  cmd('view.zoomIn', 'Zoom In', (c) => c.ctrl.setZoom(c.ctrl.zoom + 10), { isEnabled: () => true });
  cmd('view.zoomOut', 'Zoom Out', (c) => c.ctrl.setZoom(c.ctrl.zoom - 10), {
    isEnabled: () => true,
  });
  cmd('view.zoom100', '100%', (c) => c.ctrl.setZoom(100), { isEnabled: () => true });
  cmd('view.zoomSelection', 'Zoom to Selection', (c) => {
    const ctrl = c.ctrl;
    const r = ctrl.activeRange;
    if (isFullRows(r) || isFullCols(r)) return;
    const w = ctrl.sheet.cols.offset(r.right + 1) - ctrl.sheet.cols.offset(r.left);
    const h = ctrl.sheet.rows.offset(r.bottom + 1) - ctrl.sheet.rows.offset(r.top);
    const el = typeof document !== 'undefined' ? document.querySelector('.ws-grid') : null;
    const vw = (el?.clientWidth ?? 1000) - 60;
    const vh = (el?.clientHeight ?? 500) - 40;
    ctrl.setZoom(Math.min(400, Math.max(10, Math.floor(Math.min(vw / w, vh / h) * 100))));
    ctrl.revealCell({ row: r.top, col: r.left });
  });
  return reg;
}
