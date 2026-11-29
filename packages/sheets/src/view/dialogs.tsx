import { defaultRegistry, columnToLetters, type FunctionCategory } from '@workdeck/formula';
import {
  Button,
  Checkbox,
  ColorPalette,
  Dialog,
  NumberField,
  Popover,
  Select,
  Tabs,
} from '@workdeck/ui';
import { useMemo, useState, type ReactNode } from 'react';
import type { SheetController } from '../app/controller';
import { formatRange, parseRange, type CellRange } from '../model/address';
import { COND_PRESETS } from '../model/conditional';
import {
  filterValues,
  findAll,
  replaceIn,
  setColumnFilter,
  sortRange,
  type FindOptions,
  type FoundCell,
  type SortKey,
} from '../model/data';
import {
  CATEGORY_LABELS,
  buildFormat,
  formatCategory,
  formatValue,
  type FormatCategory,
} from '../model/numberFormat';
import type { CellIsOperator, ColumnFilter, FilterOperator } from '../model/sheet';
import type { BorderPreset } from '../model/document';
import type { CellStyle, StylePatch } from '../model/style';

export const FONTS = [
  'Calibri',
  'Arial',
  'Cambria',
  'Consolas',
  'Courier New',
  'Georgia',
  'Segoe UI',
  'Tahoma',
  'Times New Roman',
  'Verdana',
];
export const SIZES = [
  '8',
  '9',
  '10',
  '11',
  '12',
  '14',
  '16',
  '18',
  '20',
  '22',
  '24',
  '26',
  '28',
  '36',
  '48',
  '72',
];

function Field({ label, children }: { label: string; children: ReactNode }) {
  return (
    <label className="ws-field">
      <span>{label}</span>
      {children}
    </label>
  );
}

// ---------- Format Cells ----------

const CATEGORIES: FormatCategory[] = [
  'general',
  'number',
  'currency',
  'accounting',
  'shortDate',
  'longDate',
  'time',
  'percentage',
  'fraction',
  'scientific',
  'text',
  'custom',
];

export function FormatCellsDialog({
  ctrl,
  onClose,
  initialTab = 'number',
}: {
  ctrl: SheetController;
  onClose(): void;
  initialTab?: string;
}) {
  const style = ctrl.activeStyle;
  const value = ctrl.doc.getValue(ctrl.sheet, ctrl.sel.active.row, ctrl.sel.active.col);
  const [tab, setTab] = useState(initialTab);
  const [s, setS] = useState<CellStyle>({ ...style });
  const [category, setCategory] = useState<FormatCategory>(formatCategory(style.numFmt));
  const [decimals, setDecimals] = useState(2);
  const [thousands, setThousands] = useState(true);
  const [custom, setCustom] = useState(style.numFmt ?? 'General');
  const [border, setBorder] = useState<BorderPreset | undefined>();
  const numFmt = category === 'custom' ? custom : buildFormat(category, { decimals, thousands });
  const preview = formatValue(value ?? 1234.5, numFmt).text;
  const patch = (p: Partial<CellStyle>) => setS((x) => ({ ...x, ...p }));

  const ok = () => {
    const p: StylePatch = {
      numFmt: numFmt === 'General' ? null : numFmt,
      font: s.font ?? null,
      size: s.size ?? null,
      bold: s.bold ?? null,
      italic: s.italic ?? null,
      underline: s.underline ?? null,
      strike: s.strike ?? null,
      color: s.color ?? null,
      fill: s.fill ?? null,
      hAlign: s.hAlign ?? null,
      vAlign: s.vAlign ?? null,
      wrap: s.wrap ?? null,
      indent: s.indent || null,
    };
    ctrl.doc.transact('Format Cells', () => {
      ctrl.applyStyle(p);
      if (border) ctrl.doc.applyBorders(ctrl.sheet, ctrl.sel.ranges, border);
    });
    onClose();
  };

  return (
    <Dialog open title="Format Cells" onClose={onClose} onOk={ok} width={520}>
      <Tabs
        selected={tab}
        onSelect={setTab}
        aria-label="Format Cells"
        tabs={[
          {
            id: 'number',
            label: 'Number',
            content: (
              <div className="ws-format-number">
                <select
                  className="ws-listbox"
                  size={12}
                  aria-label="Category"
                  value={category}
                  onChange={(e) => setCategory(e.target.value as FormatCategory)}
                >
                  {CATEGORIES.map((c) => (
                    <option key={c} value={c}>
                      {CATEGORY_LABELS[c]}
                    </option>
                  ))}
                </select>
                <div className="wd-stack">
                  <div className="ws-sample">
                    Sample: <strong>{preview}</strong>
                  </div>
                  {['number', 'currency', 'accounting', 'percentage', 'scientific'].includes(
                    category,
                  ) && (
                    <NumberField
                      label="Decimal places"
                      min={0}
                      max={30}
                      precision={0}
                      value={decimals}
                      onChange={setDecimals}
                    />
                  )}
                  {category === 'number' && (
                    <Checkbox
                      label="Use 1000 Separator (,)"
                      checked={thousands}
                      onChange={setThousands}
                    />
                  )}
                  {category === 'custom' && (
                    <Field label="Type">
                      <input
                        className="ws-input"
                        aria-label="Format code"
                        value={custom}
                        onChange={(e) => setCustom(e.target.value)}
                      />
                    </Field>
                  )}
                </div>
              </div>
            ),
          },
          {
            id: 'alignment',
            label: 'Alignment',
            content: (
              <div className="wd-stack">
                <Select
                  label="Horizontal"
                  value={s.hAlign ?? 'general'}
                  onChange={(v) =>
                    patch({ hAlign: v === 'general' ? undefined : (v as CellStyle['hAlign']) })
                  }
                  options={[
                    { value: 'general', label: 'General' },
                    { value: 'left', label: 'Left' },
                    { value: 'center', label: 'Center' },
                    { value: 'right', label: 'Right' },
                    { value: 'justify', label: 'Justify' },
                  ]}
                />
                <Select
                  label="Vertical"
                  value={s.vAlign ?? 'bottom'}
                  onChange={(v) =>
                    patch({ vAlign: v === 'bottom' ? undefined : (v as CellStyle['vAlign']) })
                  }
                  options={[
                    { value: 'top', label: 'Top' },
                    { value: 'middle', label: 'Center' },
                    { value: 'bottom', label: 'Bottom' },
                  ]}
                />
                <NumberField
                  label="Indent"
                  min={0}
                  max={15}
                  precision={0}
                  value={s.indent ?? 0}
                  onChange={(indent) => patch({ indent })}
                />
                <Checkbox
                  label="Wrap text"
                  checked={!!s.wrap}
                  onChange={(wrap) => patch({ wrap })}
                />
              </div>
            ),
          },
          {
            id: 'font',
            label: 'Font',
            content: (
              <div className="wd-stack">
                <Select
                  label="Font"
                  value={s.font ?? 'Calibri'}
                  onChange={(font) => patch({ font: font === 'Calibri' ? undefined : font })}
                  options={FONTS.map((f) => ({ value: f, label: f }))}
                />
                <NumberField
                  label="Size"
                  unit="pt"
                  min={1}
                  max={409}
                  precision={1}
                  value={s.size ?? 11}
                  onChange={(size) => patch({ size: size === 11 ? undefined : size })}
                />
                <Checkbox label="Bold" checked={!!s.bold} onChange={(bold) => patch({ bold })} />
                <Checkbox
                  label="Italic"
                  checked={!!s.italic}
                  onChange={(italic) => patch({ italic })}
                />
                <Checkbox
                  label="Underline"
                  checked={!!s.underline}
                  onChange={(underline) => patch({ underline })}
                />
                <Checkbox
                  label="Strikethrough"
                  checked={!!s.strike}
                  onChange={(strike) => patch({ strike })}
                />
                <div className="ws-field">
                  <span>Color</span>
                  <ColorPalette
                    value={s.color ?? null}
                    onPick={(c) => patch({ color: c ?? undefined })}
                  />
                </div>
              </div>
            ),
          },
          {
            id: 'border',
            label: 'Border',
            content: (
              <div className="ws-border-presets" role="radiogroup" aria-label="Border presets">
                {(
                  [
                    ['none', 'None'],
                    ['outside', 'Outline'],
                    ['all', 'All'],
                    ['thickOutside', 'Thick Outline'],
                    ['bottom', 'Bottom'],
                    ['top', 'Top'],
                    ['bottomDouble', 'Bottom Double'],
                  ] as [BorderPreset, string][]
                ).map(([id, label]) => (
                  <Button
                    key={id}
                    variant={border === id ? 'primary' : 'default'}
                    role="radio"
                    aria-checked={border === id}
                    onClick={() => setBorder(id)}
                  >
                    {label}
                  </Button>
                ))}
              </div>
            ),
          },
          {
            id: 'fill',
            label: 'Fill',
            content: (
              <div className="ws-field">
                <span>Background Color</span>
                <ColorPalette
                  value={s.fill ?? null}
                  automaticLabel="No Color"
                  onPick={(c) => patch({ fill: c ?? undefined })}
                />
              </div>
            ),
          },
        ]}
      />
    </Dialog>
  );
}

// ---------- Sort ----------

export function SortDialog({
  ctrl,
  range,
  onClose,
}: {
  ctrl: SheetController;
  range: CellRange;
  onClose(): void;
}) {
  const sheet = ctrl.sheet;
  const firstRowText = useMemo(() => {
    for (let c = range.left; c <= range.right; c++) {
      if (typeof ctrl.doc.getValue(sheet, range.top, c) === 'string') return true;
    }
    return false;
  }, [ctrl.doc, sheet, range]);
  const [header, setHeader] = useState(firstRowText);
  const [levels, setLevels] = useState<SortKey[]>([{ col: range.left }]);
  const colName = (c: number) =>
    header
      ? ctrl.doc.getDisplay(sheet, range.top, c).text || `Column ${columnToLetters(c)}`
      : `Column ${columnToLetters(c)}`;
  const cols: number[] = [];
  for (let c = range.left; c <= Math.min(range.right, range.left + 200); c++) cols.push(c);
  return (
    <Dialog
      open
      title="Sort"
      width={520}
      onClose={onClose}
      onOk={() => {
        sortRange(ctrl.doc, sheet, range, levels, header);
        onClose();
      }}
    >
      <div className="wd-stack">
        <div className="ws-row">
          <Button onClick={() => setLevels((l) => [...l, { col: range.left }])}>Add Level</Button>
          <Button disabled={levels.length <= 1} onClick={() => setLevels((l) => l.slice(0, -1))}>
            Delete Level
          </Button>
          <Checkbox label="My data has headers" checked={header} onChange={setHeader} />
        </div>
        {levels.map((lvl, i) => (
          <div className="ws-row" key={i}>
            <span className="ws-sort-label">{i === 0 ? 'Sort by' : 'Then by'}</span>
            <Select
              aria-label={`Column ${i + 1}`}
              value={String(lvl.col)}
              onChange={(v) =>
                setLevels((l) => l.map((x, j) => (j === i ? { ...x, col: Number(v) } : x)))
              }
              options={cols.map((c) => ({ value: String(c), label: colName(c) }))}
            />
            <Select
              aria-label={`Order ${i + 1}`}
              value={lvl.descending ? 'desc' : 'asc'}
              onChange={(v) =>
                setLevels((l) =>
                  l.map((x, j) => (j === i ? { ...x, descending: v === 'desc' } : x)),
                )
              }
              options={[
                { value: 'asc', label: 'A to Z / Smallest to Largest' },
                { value: 'desc', label: 'Z to A / Largest to Smallest' },
              ]}
            />
          </div>
        ))}
      </div>
    </Dialog>
  );
}

// ---------- Find & Replace ----------

export function FindDialog({
  ctrl,
  replace,
  onClose,
}: {
  ctrl: SheetController;
  replace: boolean;
  onClose(): void;
}) {
  const [tab, setTab] = useState(replace ? 'replace' : 'find');
  const [query, setQuery] = useState('');
  const [replacement, setReplacement] = useState('');
  const [opts, setOpts] = useState<FindOptions>({ lookIn: 'formulas' });
  const [results, setResults] = useState<FoundCell[]>();
  const [status, setStatus] = useState('');
  const sheet = ctrl.sheet;

  const all = () => findAll(ctrl.doc, sheet, query, opts);
  const next = () => {
    const found = all();
    if (!found.length) {
      setStatus("We couldn't find what you were looking for.");
      return;
    }
    const a = ctrl.sel.active;
    const after =
      found.find((f) => f.row > a.row || (f.row === a.row && f.col > a.col)) ?? found[0]!;
    ctrl.select(after);
    setStatus('');
  };
  const options = (
    <div className="ws-row">
      <Checkbox
        label="Match case"
        checked={!!opts.matchCase}
        onChange={(matchCase) => setOpts({ ...opts, matchCase })}
      />
      <Checkbox
        label="Match entire cell contents"
        checked={!!opts.wholeCell}
        onChange={(wholeCell) => setOpts({ ...opts, wholeCell })}
      />
      <Select
        aria-label="Look in"
        value={opts.lookIn ?? 'formulas'}
        onChange={(v) => setOpts({ ...opts, lookIn: v as FindOptions['lookIn'] })}
        options={[
          { value: 'formulas', label: 'Formulas' },
          { value: 'values', label: 'Values' },
        ]}
      />
    </div>
  );
  return (
    <Dialog
      open
      title="Find and Replace"
      width={520}
      onClose={onClose}
      footer={
        <div className="ws-row ws-dialog-buttons">
          {tab === 'replace' && (
            <>
              <Button
                onClick={() => {
                  const n = replaceIn(ctrl.doc, sheet, all(), query, replacement, {
                    ...opts,
                    lookIn: 'formulas',
                  });
                  setStatus(`All done. We made ${n} replacement${n === 1 ? '' : 's'}.`);
                }}
              >
                Replace All
              </Button>
              <Button
                onClick={() => {
                  const a = ctrl.sel.active;
                  replaceIn(ctrl.doc, sheet, [a], query, replacement, {
                    ...opts,
                    lookIn: 'formulas',
                  });
                  next();
                }}
              >
                Replace
              </Button>
            </>
          )}
          <Button onClick={() => setResults(all())}>Find All</Button>
          <Button variant="primary" onClick={next}>
            Find Next
          </Button>
          <Button onClick={onClose}>Close</Button>
        </div>
      }
    >
      <Tabs
        selected={tab}
        onSelect={setTab}
        aria-label="Find and Replace"
        tabs={[
          {
            id: 'find',
            label: 'Find',
            content: (
              <div className="wd-stack">
                <Field label="Find what">
                  <input
                    className="ws-input"
                    aria-label="Find what"
                    value={query}
                    autoFocus
                    onChange={(e) => setQuery(e.target.value)}
                    onKeyDown={(e) => e.key === 'Enter' && (e.preventDefault(), next())}
                  />
                </Field>
                {options}
              </div>
            ),
          },
          {
            id: 'replace',
            label: 'Replace',
            content: (
              <div className="wd-stack">
                <Field label="Find what">
                  <input
                    className="ws-input"
                    aria-label="Find what"
                    value={query}
                    onChange={(e) => setQuery(e.target.value)}
                  />
                </Field>
                <Field label="Replace with">
                  <input
                    className="ws-input"
                    aria-label="Replace with"
                    value={replacement}
                    onChange={(e) => setReplacement(e.target.value)}
                  />
                </Field>
                {options}
              </div>
            ),
          },
        ]}
      />
      {status && <p role="status">{status}</p>}
      {results && (
        <ul className="ws-results" aria-label="Results">
          {results.slice(0, 500).map((f) => (
            <li key={`${f.row}:${f.col}`}>
              <button type="button" onClick={() => ctrl.select(f)}>
                {formatRange({ top: f.row, left: f.col, bottom: f.row, right: f.col })} —{' '}
                {ctrl.doc.getDisplay(sheet, f.row, f.col).text}
              </button>
            </li>
          ))}
          <li className="ws-muted">{results.length} cell(s) found</li>
        </ul>
      )}
    </Dialog>
  );
}

// ---------- Go To ----------

export function GoToDialog({ ctrl, onClose }: { ctrl: SheetController; onClose(): void }) {
  const [ref, setRef] = useState('');
  const [error, setError] = useState('');
  return (
    <Dialog
      open
      title="Go To"
      width={360}
      onClose={onClose}
      onOk={() => {
        if (ctrl.goTo(ref)) return onClose();
        setError('Reference isn’t valid.');
        return false;
      }}
    >
      <div className="wd-stack">
        {ctrl.doc.names.size > 0 && (
          <select
            className="ws-listbox"
            size={5}
            aria-label="Go to"
            onChange={(e) => setRef(e.target.value)}
          >
            {[...ctrl.doc.names.values()].map((n) => (
              <option key={n.name} value={n.name}>
                {n.name}
              </option>
            ))}
          </select>
        )}
        <Field label="Reference">
          <input
            className="ws-input"
            aria-label="Reference"
            autoFocus
            value={ref}
            onChange={(e) => setRef(e.target.value)}
          />
        </Field>
        {error && <p role="alert">{error}</p>}
      </div>
    </Dialog>
  );
}

// ---------- Name Manager ----------

export function NameManagerDialog({ ctrl, onClose }: { ctrl: SheetController; onClose(): void }) {
  const [name, setName] = useState('');
  const [refers, setRefers] = useState(
    `=${quote(ctrl.sheet.name)}!${formatRange(ctrl.activeRange, true)}`,
  );
  const [error, setError] = useState('');
  const [, force] = useState(0);
  return (
    <Dialog
      open
      title="Name Manager"
      width={560}
      onClose={onClose}
      footer={<Button onClick={onClose}>Close</Button>}
    >
      <div className="wd-stack">
        <table className="ws-table">
          <thead>
            <tr>
              <th>Name</th>
              <th>Value</th>
              <th>Refers To</th>
              <th />
            </tr>
          </thead>
          <tbody>
            {[...ctrl.doc.names.values()].map((n) => (
              <tr key={n.name}>
                <td>{n.name}</td>
                <td>{nameValue(ctrl, n.formula)}</td>
                <td>={n.formula}</td>
                <td>
                  <Button
                    variant="subtle"
                    aria-label={`Delete ${n.name}`}
                    onClick={() => {
                      ctrl.doc.removeName(n.name);
                      force((x) => x + 1);
                    }}
                  >
                    Delete
                  </Button>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
        <div className="ws-row">
          <input
            className="ws-input"
            aria-label="New name"
            placeholder="Name"
            value={name}
            onChange={(e) => setName(e.target.value)}
          />
          <input
            className="ws-input"
            aria-label="Refers to"
            value={refers}
            onChange={(e) => setRefers(e.target.value)}
          />
          <Button
            onClick={() => {
              const err = ctrl.doc.defineName(name.trim(), refers);
              setError(err ?? '');
              if (!err) setName('');
            }}
          >
            New
          </Button>
        </div>
        {error && <p role="alert">{error}</p>}
      </div>
    </Dialog>
  );
}

function nameValue(ctrl: SheetController, formula: string): string {
  const p = parseRange(formula);
  if (!p) return '';
  const s = p.sheet ? ctrl.doc.getSheet(p.sheet) : ctrl.sheet;
  if (!s) return '#REF!';
  if (p.range.top === p.range.bottom && p.range.left === p.range.right)
    return ctrl.doc.getDisplay(s, p.range.top, p.range.left).text;
  return '{…}';
}

function quote(name: string): string {
  return /^[A-Za-z_][\w.]*$/.test(name) && !/^[A-Za-z]{1,3}\d+$/.test(name)
    ? name
    : `'${name.replace(/'/g, "''")}'`;
}

// ---------- Conditional formatting rule ----------

export type CondDialogKind = CellIsOperator | 'containsText' | 'duplicate';

const COND_TITLES: Record<CondDialogKind, string> = {
  gt: 'Greater Than',
  lt: 'Less Than',
  ge: 'Greater Than or Equal To',
  le: 'Less Than or Equal To',
  eq: 'Equal To',
  ne: 'Not Equal To',
  between: 'Between',
  containsText: 'Text that Contains',
  duplicate: 'Duplicate Values',
};

export function CondRuleDialog({
  ctrl,
  kind,
  onClose,
}: {
  ctrl: SheetController;
  kind: CondDialogKind;
  onClose(): void;
}) {
  const [a, setA] = useState('');
  const [b, setB] = useState('');
  const [preset, setPreset] = useState(COND_PRESETS[0]!.id);
  const [unique, setUnique] = useState(false);
  const style = COND_PRESETS.find((p) => p.id === preset)!.style;
  return (
    <Dialog
      open
      title={COND_TITLES[kind]}
      width={460}
      onClose={onClose}
      onOk={() => {
        const sheet = ctrl.sheet;
        const id = ctrl.doc.nextId('cf');
        const ranges = ctrl.sel.ranges.map((r) => ({ ...r }));
        const rule =
          kind === 'containsText'
            ? { id, ranges, type: 'containsText' as const, text: a, style }
            : kind === 'duplicate'
              ? { id, ranges, type: 'duplicate' as const, unique, style }
              : {
                  id,
                  ranges,
                  type: 'cellIs' as const,
                  operator: kind,
                  values: (kind === 'between' ? [a, b] : [a]) as [string] | [string, string],
                  style,
                };
        ctrl.doc.transact('Conditional Formatting', () =>
          ctrl.doc.setSheetProp(sheet, 'condFormats', [...sheet.condFormats, rule]),
        );
        onClose();
      }}
    >
      <div className="wd-stack">
        {kind === 'duplicate' ? (
          <Select
            label="Format cells that contain"
            value={unique ? 'unique' : 'duplicate'}
            onChange={(v) => setUnique(v === 'unique')}
            options={[
              { value: 'duplicate', label: 'Duplicate' },
              { value: 'unique', label: 'Unique' },
            ]}
          />
        ) : (
          <div className="ws-row">
            <input
              className="ws-input"
              aria-label="Value"
              autoFocus
              value={a}
              onChange={(e) => setA(e.target.value)}
            />
            {kind === 'between' && (
              <>
                <span>and</span>
                <input
                  className="ws-input"
                  aria-label="Second value"
                  value={b}
                  onChange={(e) => setB(e.target.value)}
                />
              </>
            )}
          </div>
        )}
        <Select
          label="with"
          value={preset}
          onChange={setPreset}
          options={COND_PRESETS.map((p) => ({ value: p.id, label: p.label }))}
        />
      </div>
    </Dialog>
  );
}

// ---------- Insert / Delete cells ----------

export function ShiftDialog({
  ctrl,
  mode,
  onClose,
}: {
  ctrl: SheetController;
  mode: 'insert' | 'delete';
  onClose(): void;
}) {
  const [choice, setChoice] = useState(mode === 'insert' ? 'cellsDown' : 'cellsUp');
  const options =
    mode === 'insert'
      ? [
          { value: 'cellsRight', label: 'Shift cells right' },
          { value: 'cellsDown', label: 'Shift cells down' },
          { value: 'rows', label: 'Entire row' },
          { value: 'cols', label: 'Entire column' },
        ]
      : [
          { value: 'cellsLeft', label: 'Shift cells left' },
          { value: 'cellsUp', label: 'Shift cells up' },
          { value: 'rows', label: 'Entire row' },
          { value: 'cols', label: 'Entire column' },
        ];
  return (
    <Dialog
      open
      title={mode === 'insert' ? 'Insert' : 'Delete'}
      width={300}
      onClose={onClose}
      onOk={() => {
        if (mode === 'insert') ctrl.insert(choice as 'rows' | 'cols' | 'cellsRight' | 'cellsDown');
        else ctrl.remove(choice as 'rows' | 'cols' | 'cellsLeft' | 'cellsUp');
        onClose();
      }}
    >
      <div className="wd-stack" role="radiogroup">
        {options.map((o) => (
          <label key={o.value} className="wd-checkbox">
            <input
              type="radio"
              name="shift"
              checked={choice === o.value}
              onChange={() => setChoice(o.value)}
            />
            <span>{o.label}</span>
          </label>
        ))}
      </div>
    </Dialog>
  );
}

// ---------- Row height / column width ----------

export function SizeDialog({
  ctrl,
  axis,
  onClose,
}: {
  ctrl: SheetController;
  axis: 'row' | 'col';
  onClose(): void;
}) {
  const a = axis === 'row' ? ctrl.sheet.rows : ctrl.sheet.cols;
  const i = axis === 'row' ? ctrl.sel.active.row : ctrl.sel.active.col;
  // Rows in points, columns in characters, like Excel.
  const [v, setV] = useState(
    axis === 'row'
      ? Math.round(a.size(i) * 0.75 * 4) / 4
      : Math.round(((a.size(i) - 5) / 7) * 100) / 100,
  );
  return (
    <Dialog
      open
      title={axis === 'row' ? 'Row Height' : 'Column Width'}
      width={300}
      onClose={onClose}
      onOk={() => {
        ctrl.setSize(axis, axis === 'row' ? Math.round(v / 0.75) : Math.round(v * 7 + 5));
        onClose();
      }}
    >
      <NumberField
        label={axis === 'row' ? 'Row height' : 'Column width'}
        min={0}
        max={axis === 'row' ? 409 : 255}
        value={v}
        onChange={setV}
      />
    </Dialog>
  );
}

// ---------- Insert Function ----------

const CATEGORY_NAMES: Record<FunctionCategory, string> = {
  math: 'Math & Trig',
  statistical: 'Statistical',
  logical: 'Logical',
  text: 'Text',
  lookup: 'Lookup & Reference',
  information: 'Information',
  date: 'Date & Time',
};
export { CATEGORY_NAMES };

export function InsertFunctionDialog({
  ctrl,
  onClose,
}: {
  ctrl: SheetController;
  onClose(): void;
}) {
  const [cat, setCat] = useState<string>('all');
  const [q, setQ] = useState('');
  const list = defaultRegistry
    .list()
    .filter(
      (d) =>
        (cat === 'all' || d.category === cat) &&
        (!q ||
          d.name.includes(q.toUpperCase()) ||
          d.description.toLowerCase().includes(q.toLowerCase())),
    );
  const [pick, setPick] = useState(list[0]?.name ?? 'SUM');
  const def = defaultRegistry.get(pick);
  return (
    <Dialog
      open
      title="Insert Function"
      width={480}
      onClose={onClose}
      onOk={() => {
        onClose();
        ctrl.insertFunction(pick);
      }}
    >
      <div className="wd-stack">
        <input
          className="ws-input"
          aria-label="Search for a function"
          placeholder="Search for a function"
          value={q}
          onChange={(e) => setQ(e.target.value)}
        />
        <Select
          label="Category"
          value={cat}
          onChange={setCat}
          options={[
            { value: 'all', label: 'All' },
            ...Object.entries(CATEGORY_NAMES).map(([value, label]) => ({ value, label })),
          ]}
        />
        <select
          className="ws-listbox"
          size={8}
          aria-label="Functions"
          value={pick}
          onChange={(e) => setPick(e.target.value)}
        >
          {list.map((d) => (
            <option key={d.name} value={d.name}>
              {d.name}
            </option>
          ))}
        </select>
        {def && (
          <p>
            <strong>
              {def.name}({def.args.map((a) => (a.optional ? `[${a.name}]` : a.name)).join(', ')})
            </strong>
            <br />
            {def.description}
          </p>
        )}
      </div>
    </Dialog>
  );
}

// ---------- Messages ----------

export function MessageDialog({
  title,
  message,
  onClose,
  onOk,
}: {
  title: string;
  message: string;
  onClose(): void;
  onOk?(): void;
}) {
  return (
    <Dialog
      open
      title={title}
      width={380}
      onClose={onClose}
      onOk={() => {
        onOk?.();
        onClose();
      }}
      footer={
        onOk ? undefined : (
          <Button variant="primary" onClick={onClose}>
            OK
          </Button>
        )
      }
    >
      <p>{message}</p>
    </Dialog>
  );
}

// ---------- AutoFilter dropdown ----------

const TEXT_OPS: { value: FilterOperator; label: string }[] = [
  { value: 'eq', label: 'equals' },
  { value: 'ne', label: 'does not equal' },
  { value: 'gt', label: 'is greater than' },
  { value: 'ge', label: 'is greater than or equal to' },
  { value: 'lt', label: 'is less than' },
  { value: 'le', label: 'is less than or equal to' },
  { value: 'beginsWith', label: 'begins with' },
  { value: 'endsWith', label: 'ends with' },
  { value: 'contains', label: 'contains' },
  { value: 'notContains', label: 'does not contain' },
];

export function FilterMenu({
  ctrl,
  col,
  anchor,
  onClose,
}: {
  ctrl: SheetController;
  col: number;
  anchor: HTMLElement;
  onClose(): void;
}) {
  const sheet = ctrl.sheet;
  const f = sheet.filter!;
  const range = f.range;
  const current = f.columns[col];
  const { values, blanks } = useMemo(
    () =>
      filterValues(
        ctrl.doc,
        sheet,
        {
          ...range,
          bottom: Math.max(range.bottom, ctrl.doc.usedRange(sheet)?.bottom ?? range.bottom),
        },
        col,
      ),
    [ctrl.doc, sheet, range, col],
  );
  const [checked, setChecked] = useState<Set<string>>(
    () => new Set(current?.kind === 'values' ? current.values : values),
  );
  const [blankOn, setBlankOn] = useState(current?.kind === 'values' ? current.blanks : true);
  const [search, setSearch] = useState('');
  const [op, setOp] = useState<FilterOperator>(
    current?.kind === 'condition' ? current.conditions[0]!.operator : 'contains',
  );
  const [opValue, setOpValue] = useState(
    current?.kind === 'condition' ? current.conditions[0]!.value : '',
  );
  const shown = values.filter((v) => v.toLowerCase().includes(search.toLowerCase()));
  const all = shown.every((v) => checked.has(v)) && blankOn;
  const sortBy = (descending: boolean) => {
    sortRange(
      ctrl.doc,
      sheet,
      {
        ...range,
        bottom: Math.max(range.bottom, ctrl.doc.usedRange(sheet)?.bottom ?? range.bottom),
      },
      [{ col, descending }],
      true,
    );
    onClose();
  };
  const apply = (criteria: ColumnFilter | undefined) => {
    setColumnFilter(ctrl.doc, sheet, col, criteria);
    onClose();
  };
  return (
    <Popover
      anchor={anchor}
      open
      onClose={onClose}
      placement="bottom-end"
      className="ws-filter-menu"
      aria-label="Filter"
    >
      <div className="ws-filter">
        <button type="button" className="ws-filter-item" onClick={() => sortBy(false)}>
          Sort A to Z
        </button>
        <button type="button" className="ws-filter-item" onClick={() => sortBy(true)}>
          Sort Z to A
        </button>
        <button
          type="button"
          className="ws-filter-item"
          disabled={!current}
          onClick={() => apply(undefined)}
        >
          Clear Filter
        </button>
        <div className="ws-filter-cond">
          <select
            aria-label="Condition"
            value={op}
            onChange={(e) => setOp(e.target.value as FilterOperator)}
          >
            {TEXT_OPS.map((o) => (
              <option key={o.value} value={o.value}>
                {o.label}
              </option>
            ))}
          </select>
          <input
            className="ws-input"
            aria-label="Condition value"
            value={opValue}
            onChange={(e) => setOpValue(e.target.value)}
            onKeyDown={(e) =>
              e.key === 'Enter' &&
              opValue &&
              apply({
                kind: 'condition',
                conditions: [{ operator: op, value: opValue }],
                join: 'and',
              })
            }
          />
          <Button
            disabled={!opValue}
            onClick={() =>
              apply({
                kind: 'condition',
                conditions: [{ operator: op, value: opValue }],
                join: 'and',
              })
            }
          >
            Apply
          </Button>
        </div>
        <input
          className="ws-input"
          aria-label="Search values"
          placeholder="Search"
          value={search}
          onChange={(e) => setSearch(e.target.value)}
        />
        <div className="ws-filter-list">
          <Checkbox
            label="(Select All)"
            checked={all}
            onChange={(on) => {
              setChecked(on ? new Set(values) : new Set());
              setBlankOn(on);
            }}
          />
          {shown.slice(0, 1000).map((v) => (
            <Checkbox
              key={v}
              label={v}
              checked={checked.has(v)}
              onChange={(on) =>
                setChecked((s) => {
                  const n = new Set(s);
                  if (on) n.add(v);
                  else n.delete(v);
                  return n;
                })
              }
            />
          ))}
          {blanks && <Checkbox label="(Blanks)" checked={blankOn} onChange={setBlankOn} />}
        </div>
        <div className="ws-row ws-dialog-buttons">
          <Button
            variant="primary"
            onClick={() =>
              apply(
                checked.size === values.length && (blankOn || !blanks)
                  ? undefined
                  : { kind: 'values', values: [...checked], blanks: blankOn },
              )
            }
          >
            OK
          </Button>
          <Button onClick={onClose}>Cancel</Button>
        </div>
      </div>
    </Popover>
  );
}
