import { defaultRegistry, type FunctionCategory } from '@workdeck/formula';
import type { MenuItemDef, RibbonDefinition } from '@workdeck/ui';
import type { AppCtx } from '../app/commands';
import { COLOR_SCALES } from '../model/conditional';
import { formatCategory, CATEGORY_LABELS, type FormatCategory } from '../model/numberFormat';
import { FONTS, SIZES } from './dialogs';
import { SheetIcons as I } from './icons';

const NUMBER_CHOICES: FormatCategory[] = ['general', 'number', 'currency', 'accounting', 'shortDate', 'longDate', 'time', 'percentage', 'fraction', 'scientific', 'text'];
const NUMBER_CMD: Partial<Record<FormatCategory, string>> = {
  general: 'number.general',
  number: 'number.number',
  currency: 'number.currency',
  accounting: 'number.accounting',
  shortDate: 'number.shortDate',
  longDate: 'number.longDate',
  time: 'number.time',
  percentage: 'number.percentage',
  fraction: 'number.fraction',
  scientific: 'number.scientific',
  text: 'number.text',
};

function fnMenu(ctx: AppCtx, cats: FunctionCategory[]): MenuItemDef[] {
  return defaultRegistry
    .list()
    .filter((d) => cats.includes(d.category))
    .map((d) => ({ id: `fn-${d.name}`, label: d.name, description: d.description, onSelect: () => ctx.ctrl.insertFunction(d.name) }));
}

const autoSumItems: MenuItemDef[] = [
  { id: 'sum', command: 'formula.autosum.sum', label: 'Sum' },
  { id: 'avg', command: 'formula.autosum.average' },
  { id: 'count', command: 'formula.autosum.count' },
  { id: 'max', command: 'formula.autosum.max' },
  { id: 'min', command: 'formula.autosum.min' },
  { type: 'separator' },
  { id: 'more', command: 'formula.insert', label: 'More Functions…' },
];

/** Excel-like ribbon: Home, Insert, Formulas, Data, View. */
export function sheetsRibbon(ctx: AppCtx): RibbonDefinition {
  const { ctrl } = ctx;
  const style = ctrl.activeStyle;
  const category = formatCategory(style.numFmt);
  return {
    fileTab: { onOpen: () => ctx.openBackstage() },
    tabs: [
      {
        id: 'home',
        label: 'Home',
        keytip: 'H',
        groups: [
          {
            id: 'clipboard',
            label: 'Clipboard',
            icon: 'paste',
            priority: 2,
            controls: [
              {
                type: 'split',
                id: 'paste',
                command: 'edit.paste',
                icon: 'paste',
                size: 'large',
                keytip: 'V',
                items: [
                  { id: 'p-all', command: 'edit.paste' },
                  { id: 'p-values', command: 'edit.pasteValues' },
                  { id: 'p-formulas', command: 'edit.pasteFormulas' },
                  { id: 'p-formats', command: 'edit.pasteFormats' },
                  { id: 'p-transpose', command: 'edit.pasteTranspose' },
                ],
              },
              { type: 'button', id: 'cut', command: 'edit.cut', icon: 'cut', keytip: 'X' },
              { type: 'button', id: 'copy', command: 'edit.copy', icon: 'copy', keytip: 'C' },
              { type: 'toggle', id: 'painter', command: 'edit.formatPainter', icon: 'formatPainter', keytip: 'FP' },
            ],
          },
          {
            id: 'font',
            label: 'Font',
            icon: 'fontColor',
            dialogLauncher: 'format.fontDialog',
            priority: 5,
            controls: [
              {
                type: 'row',
                id: 'font-row1',
                controls: [
                  {
                    type: 'combo',
                    id: 'font-name',
                    label: 'Font',
                    keytip: 'FF',
                    value: style.font ?? 'Calibri',
                    options: FONTS,
                    width: 120,
                    editable: true,
                    onChange: (font) => {
                      ctrl.applyStyle({ font: font === 'Calibri' ? null : font });
                      ctx.focusGrid();
                    },
                    renderOption: (font) => <span style={{ fontFamily: font }}>{font}</span>,
                  },
                  {
                    type: 'combo',
                    id: 'font-size',
                    label: 'Font Size',
                    keytip: 'FS',
                    value: String(style.size ?? 11),
                    options: SIZES,
                    width: 48,
                    editable: true,
                    onChange: (v) => {
                      const size = parseFloat(v);
                      if (size >= 1 && size <= 409) ctrl.applyStyle({ size: size === 11 ? null : size });
                      ctx.focusGrid();
                    },
                  },
                  { type: 'button', id: 'grow', command: 'format.grow', icon: 'growFont', keytip: 'FG' },
                  { type: 'button', id: 'shrink', command: 'format.shrink', icon: 'shrinkFont', keytip: 'FK' },
                ],
              },
              {
                type: 'row',
                id: 'font-row2',
                controls: [
                  { type: 'toggle', id: 'bold', command: 'format.bold', icon: 'bold', keytip: '1' },
                  { type: 'toggle', id: 'italic', command: 'format.italic', icon: 'italic', keytip: '2' },
                  { type: 'toggle', id: 'underline', command: 'format.underline', icon: 'underline', keytip: '3' },
                  { type: 'toggle', id: 'strike', command: 'format.strike', icon: 'strikethrough', keytip: '4' },
                  {
                    type: 'split',
                    id: 'borders',
                    command: 'border.bottom',
                    icon: 'borders',
                    size: 'small',
                    keytip: 'B',
                    label: 'Borders',
                    items: [
                      { id: 'b-bottom', command: 'border.bottom' },
                      { id: 'b-top', command: 'border.top' },
                      { id: 'b-left', command: 'border.left' },
                      { id: 'b-right', command: 'border.right' },
                      { type: 'separator' },
                      { id: 'b-none', command: 'border.none' },
                      { id: 'b-all', command: 'border.all' },
                      { id: 'b-outside', command: 'border.outside' },
                      { id: 'b-thick', command: 'border.thickOutside' },
                      { type: 'separator' },
                      { id: 'b-double', command: 'border.bottomDouble' },
                      { id: 'b-thickbottom', command: 'border.bottomThick' },
                      { id: 'b-topbottom', command: 'border.topBottom' },
                    ],
                  },
                  {
                    type: 'color',
                    id: 'fill-color',
                    label: 'Fill Color',
                    icon: 'highlight',
                    keytip: 'H',
                    value: style.fill ?? '#FFFF00',
                    automaticLabel: 'No Fill',
                    onChange: (fill) => ctrl.applyStyle({ fill }),
                  },
                  {
                    type: 'color',
                    id: 'font-color',
                    label: 'Font Color',
                    icon: 'fontColor',
                    keytip: 'FC',
                    value: style.color ?? '#FF0000',
                    onChange: (color) => ctrl.applyStyle({ color }),
                  },
                ],
              },
            ],
          },
          {
            id: 'alignment',
            label: 'Alignment',
            icon: 'alignLeft',
            dialogLauncher: 'format.alignDialog',
            priority: 4,
            controls: [
              {
                type: 'row',
                id: 'al-row1',
                controls: [
                  { type: 'toggle', id: 'top', command: 'format.valign.top', icon: I.alignTop, keytip: 'AT' },
                  { type: 'toggle', id: 'middle', command: 'format.valign.middle', icon: I.alignMiddle, keytip: 'AM' },
                  { type: 'toggle', id: 'bottom', command: 'format.valign.bottom', icon: I.alignBottom, keytip: 'AB' },
                  { type: 'toggle', id: 'wrap', command: 'format.wrap', icon: I.wrap, keytip: 'W' },
                ],
              },
              {
                type: 'row',
                id: 'al-row2',
                controls: [
                  { type: 'toggle', id: 'left', command: 'format.align.left', icon: 'alignLeft', keytip: 'AL' },
                  { type: 'toggle', id: 'center', command: 'format.align.center', icon: 'alignCenter', keytip: 'AC' },
                  { type: 'toggle', id: 'right', command: 'format.align.right', icon: 'alignRight', keytip: 'AR' },
                  { type: 'button', id: 'outdent', command: 'format.outdent', icon: 'outdent', keytip: '5' },
                  { type: 'button', id: 'indent', command: 'format.indent', icon: 'indent', keytip: '6' },
                  {
                    type: 'split',
                    id: 'merge',
                    command: 'format.mergeCenter',
                    icon: I.merge,
                    size: 'small',
                    keytip: 'M',
                    items: [
                      { id: 'm-center', command: 'format.mergeCenter' },
                      { id: 'm-across', command: 'format.mergeAcross' },
                      { id: 'm-merge', command: 'format.merge' },
                      { id: 'm-unmerge', command: 'format.unmerge' },
                    ],
                  },
                ],
              },
            ],
          },
          {
            id: 'number',
            label: 'Number',
            icon: I.currency,
            dialogLauncher: 'format.numberDialog',
            priority: 3,
            controls: [
              {
                type: 'combo',
                id: 'num-format',
                label: 'Number Format',
                keytip: 'N',
                value: CATEGORY_LABELS[category],
                options: NUMBER_CHOICES.map((c) => CATEGORY_LABELS[c]),
                width: 110,
                onChange: (label) => {
                  const cat = NUMBER_CHOICES.find((c) => CATEGORY_LABELS[c] === label);
                  const id = cat && NUMBER_CMD[cat];
                  if (id) ctx.run(id);
                  ctx.focusGrid();
                },
              },
              {
                type: 'row',
                id: 'num-row',
                controls: [
                  { type: 'button', id: 'acct', command: 'number.accounting', icon: I.currency, keytip: 'AN' },
                  { type: 'button', id: 'pct', command: 'number.percent', icon: I.percent, keytip: 'P' },
                  { type: 'button', id: 'comma', command: 'number.comma', icon: I.comma, keytip: 'K' },
                  { type: 'button', id: 'inc', command: 'number.increaseDecimal', icon: I.incDecimal, keytip: '0' },
                  { type: 'button', id: 'dec', command: 'number.decreaseDecimal', icon: I.decDecimal, keytip: '9' },
                ],
              },
            ],
          },
          {
            id: 'styles',
            label: 'Styles',
            icon: I.condFormat,
            priority: 1,
            controls: [
              {
                type: 'menu',
                id: 'cond',
                label: 'Conditional Formatting',
                icon: I.condFormat,
                size: 'large',
                keytip: 'L',
                items: [
                  {
                    id: 'highlight',
                    label: 'Highlight Cells Rules',
                    items: [
                      { id: 'gt', command: 'cf.gt' },
                      { id: 'lt', command: 'cf.lt' },
                      { id: 'between', command: 'cf.between' },
                      { id: 'eq', command: 'cf.eq' },
                      { id: 'text', command: 'cf.text' },
                      { id: 'dup', command: 'cf.duplicate' },
                    ],
                  },
                  {
                    id: 'scales',
                    label: 'Color Scales',
                    items: COLOR_SCALES.map((s) => ({ id: s.id, command: `cf.scale.${s.id}`, label: s.label })),
                  },
                  { type: 'separator' },
                  {
                    id: 'clear',
                    label: 'Clear Rules',
                    items: [
                      { id: 'clear-sel', command: 'cf.clearSelection' },
                      { id: 'clear-sheet', command: 'cf.clearSheet' },
                    ],
                  },
                ],
              },
            ],
          },
          {
            id: 'cells',
            label: 'Cells',
            icon: I.insertCells,
            priority: 2,
            controls: [
              {
                type: 'split',
                id: 'insert',
                command: 'cells.insertDialog',
                icon: I.insertCells,
                label: 'Insert',
                size: 'large',
                keytip: 'I',
                items: [
                  { id: 'i-cells', command: 'cells.insertDialog' },
                  { id: 'i-rows', command: 'cells.insertRows' },
                  { id: 'i-cols', command: 'cells.insertCols' },
                  { id: 'i-sheet', command: 'sheet.insert' },
                ],
              },
              {
                type: 'split',
                id: 'delete',
                command: 'cells.deleteDialog',
                icon: I.deleteCells,
                label: 'Delete',
                size: 'large',
                keytip: 'D',
                items: [
                  { id: 'd-cells', command: 'cells.deleteDialog' },
                  { id: 'd-rows', command: 'cells.deleteRows' },
                  { id: 'd-cols', command: 'cells.deleteCols' },
                ],
              },
              {
                type: 'menu',
                id: 'format',
                label: 'Format',
                icon: I.formatCells,
                size: 'large',
                keytip: 'O',
                items: [
                  { type: 'header', label: 'Cell Size' },
                  { id: 'rh', command: 'cells.rowHeight' },
                  { id: 'arh', command: 'cells.autofitRow' },
                  { id: 'cw', command: 'cells.colWidth' },
                  { id: 'acw', command: 'cells.autofitCol' },
                  { type: 'header', label: 'Visibility' },
                  { id: 'hr', command: 'cells.hideRows' },
                  { id: 'ur', command: 'cells.unhideRows' },
                  { id: 'hc', command: 'cells.hideCols' },
                  { id: 'uc', command: 'cells.unhideCols' },
                  { type: 'separator' },
                  { id: 'fc', command: 'format.cells' },
                ],
              },
            ],
          },
          {
            id: 'editing',
            label: 'Editing',
            icon: I.autoSum,
            priority: 3,
            controls: [
              { type: 'split', id: 'autosum', command: 'formula.autosum.sum', icon: I.autoSum, size: 'small', keytip: 'U', items: autoSumItems },
              {
                type: 'menu',
                id: 'fill',
                label: 'Fill',
                icon: I.fill,
                size: 'small',
                keytip: 'FI',
                items: [
                  { id: 'f-down', command: 'edit.fillDown', label: 'Down' },
                  { id: 'f-right', command: 'edit.fillRight', label: 'Right' },
                  { id: 'f-up', command: 'edit.fillUp', label: 'Up' },
                  { id: 'f-left', command: 'edit.fillLeft', label: 'Left' },
                ],
              },
              {
                type: 'menu',
                id: 'clear',
                label: 'Clear',
                icon: I.clear,
                size: 'small',
                keytip: 'E',
                items: [
                  { id: 'c-all', command: 'edit.clearAll' },
                  { id: 'c-formats', command: 'edit.clearFormats' },
                  { id: 'c-contents', command: 'edit.clearContents' },
                ],
              },
              {
                type: 'menu',
                id: 'sortfilter',
                label: 'Sort & Filter',
                icon: 'sort',
                size: 'large',
                keytip: 'S',
                items: [
                  { id: 's-asc', command: 'data.sortAsc' },
                  { id: 's-desc', command: 'data.sortDesc' },
                  { id: 's-custom', command: 'data.sort' },
                  { type: 'separator' },
                  { id: 's-filter', command: 'data.filter' },
                  { id: 's-clear', command: 'data.clearFilter' },
                  { id: 's-reapply', command: 'data.reapply' },
                ],
              },
              {
                type: 'menu',
                id: 'findselect',
                label: 'Find & Select',
                icon: 'find',
                size: 'large',
                keytip: 'FD',
                items: [
                  { id: 'find', command: 'edit.find' },
                  { id: 'replace', command: 'edit.replace' },
                  { id: 'goto', command: 'edit.goto' },
                ],
              },
            ],
          },
        ],
      },
      {
        id: 'insert',
        label: 'Insert',
        keytip: 'N',
        groups: [
          {
            id: 'charts',
            label: 'Charts',
            icon: I.columnChart,
            controls: [
              { type: 'button', id: 'ch-col', command: 'insert.chart.column', icon: I.columnChart, size: 'large', label: 'Column', keytip: 'C' },
              { type: 'button', id: 'ch-bar', command: 'insert.chart.bar', icon: I.barChart, size: 'large', label: 'Bar', keytip: 'B' },
              { type: 'button', id: 'ch-line', command: 'insert.chart.line', icon: I.lineChart, size: 'large', label: 'Line', keytip: 'N' },
              { type: 'button', id: 'ch-pie', command: 'insert.chart.pie', icon: I.pieChart, size: 'large', label: 'Pie', keytip: 'P' },
              { type: 'button', id: 'ch-scatter', command: 'insert.chart.scatter', icon: I.scatterChart, size: 'large', label: 'Scatter', keytip: 'D' },
              { type: 'button', id: 'ch-area', command: 'insert.chart.area', icon: I.areaChart, size: 'large', label: 'Area', keytip: 'A' },
            ],
          },
          {
            id: 'ins-fn',
            label: 'Functions',
            icon: I.fx,
            controls: [{ type: 'button', id: 'ins-function', command: 'formula.insert', icon: I.fx, size: 'large', label: 'Function', keytip: 'F' }],
          },
        ],
      },
      {
        id: 'formulas',
        label: 'Formulas',
        keytip: 'M',
        groups: [
          {
            id: 'library',
            label: 'Function Library',
            icon: I.fx,
            controls: [
              { type: 'button', id: 'fx', command: 'formula.insert', icon: I.fx, size: 'large', label: 'Insert Function', keytip: 'F' },
              { type: 'split', id: 'f-autosum', command: 'formula.autosum.sum', icon: I.autoSum, size: 'large', label: 'AutoSum', keytip: 'U', items: autoSumItems },
              { type: 'menu', id: 'f-logical', label: 'Logical', icon: I.logical, size: 'large', keytip: 'L', items: fnMenu(ctx, ['logical']) },
              { type: 'menu', id: 'f-text', label: 'Text', icon: I.textFn, size: 'large', keytip: 'T', items: fnMenu(ctx, ['text']) },
              { type: 'menu', id: 'f-date', label: 'Date & Time', icon: I.dateFn, size: 'large', keytip: 'E', items: fnMenu(ctx, ['date']) },
              { type: 'menu', id: 'f-lookup', label: 'Lookup & Reference', icon: I.lookupFn, size: 'large', keytip: 'O', items: fnMenu(ctx, ['lookup']) },
              { type: 'menu', id: 'f-math', label: 'Math & Trig', icon: I.mathFn, size: 'large', keytip: 'G', items: fnMenu(ctx, ['math']) },
              {
                type: 'menu',
                id: 'f-more',
                label: 'More Functions',
                icon: I.moreFn,
                size: 'large',
                keytip: 'Q',
                items: [
                  { id: 'stat', label: 'Statistical', items: fnMenu(ctx, ['statistical']) },
                  { id: 'info', label: 'Information', items: fnMenu(ctx, ['information']) },
                ],
              },
            ],
          },
          {
            id: 'names',
            label: 'Defined Names',
            icon: I.names,
            controls: [{ type: 'button', id: 'name-manager', command: 'formula.names', icon: I.names, size: 'large', label: 'Name Manager', keytip: 'N' }],
          },
          {
            id: 'calc',
            label: 'Calculation',
            icon: I.calc,
            controls: [
              {
                type: 'menu',
                id: 'calc-options',
                label: 'Calculation Options',
                icon: I.calc,
                size: 'large',
                keytip: 'X',
                items: [
                  { id: 'auto', command: 'formula.calcAuto' },
                  { id: 'manual', command: 'formula.calcManual' },
                ],
              },
              { type: 'button', id: 'calc-now', command: 'formula.calcNow', icon: I.calc, keytip: 'B' },
              { type: 'button', id: 'calc-sheet', command: 'formula.calcSheet', icon: I.calc, keytip: 'J' },
            ],
          },
        ],
      },
      {
        id: 'data',
        label: 'Data',
        keytip: 'A',
        groups: [
          {
            id: 'sortfilter',
            label: 'Sort & Filter',
            icon: 'sort',
            controls: [
              { type: 'button', id: 'asc', command: 'data.sortAsc', icon: I.sortAsc, keytip: 'SA' },
              { type: 'button', id: 'desc', command: 'data.sortDesc', icon: I.sortDesc, keytip: 'SD' },
              { type: 'button', id: 'sort', command: 'data.sort', icon: 'sort', size: 'large', label: 'Sort', keytip: 'SS' },
              { type: 'toggle', id: 'filter', command: 'data.filter', icon: I.filter, size: 'large', keytip: 'T' },
              { type: 'button', id: 'clear', command: 'data.clearFilter', icon: I.clear, keytip: 'C' },
              { type: 'button', id: 'reapply', command: 'data.reapply', icon: I.filter, keytip: 'Y' },
            ],
          },
        ],
      },
      {
        id: 'view',
        label: 'View',
        keytip: 'W',
        groups: [
          {
            id: 'show',
            label: 'Show',
            icon: 'gridlines',
            controls: [
              { type: 'toggle', id: 'gridlines', command: 'view.gridlines', icon: 'gridlines', keytip: 'G' },
              { type: 'toggle', id: 'headings', command: 'view.headings', icon: I.headings, keytip: 'H' },
            ],
          },
          {
            id: 'zoom',
            label: 'Zoom',
            icon: 'zoom',
            controls: [
              { type: 'button', id: 'zoom-in', command: 'view.zoomIn', icon: 'zoom', size: 'large', label: 'Zoom In', keytip: 'Q' },
              { type: 'button', id: 'zoom-100', command: 'view.zoom100', icon: I.hundred, size: 'large', keytip: 'J' },
              { type: 'button', id: 'zoom-sel', command: 'view.zoomSelection', icon: I.zoomSel, size: 'large', keytip: 'G' },
            ],
          },
          {
            id: 'window',
            label: 'Window',
            icon: I.freeze,
            controls: [
              {
                type: 'menu',
                id: 'freeze',
                label: 'Freeze Panes',
                icon: I.freeze,
                size: 'large',
                keytip: 'F',
                items: [
                  { id: 'fp', command: 'view.freezePanes' },
                  { id: 'fr', command: 'view.freezeRow' },
                  { id: 'fc', command: 'view.freezeCol' },
                  { id: 'uf', command: 'view.unfreeze' },
                ],
              },
            ],
          },
        ],
      },
    ],
  };
}
