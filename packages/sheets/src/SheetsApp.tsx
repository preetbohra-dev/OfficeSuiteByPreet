import {
  Assistant,
  Backstage,
  BACKSTAGE_DEFAULTS,
  Button,
  CommandPalette,
  CommandProvider,
  Menu,
  QuickAccessToolbar,
  Ribbon,
  StatusBar,
  StatusBarItem,
  TitleBar,
  type BackstagePage,
  type MenuItemDef,
} from '@workdeck/ui';
import { useCallback, useEffect, useMemo, useRef, useState, type KeyboardEvent } from 'react';
import { MacrosDialog } from './view/MacrosDialog';
import { buildRegistry, type AppCtx, type DialogRequest } from './app/commands';
import { SheetController } from './app/controller';
import { readDelimited, writeDelimited } from './io/csv';
import { readOdsWorkbook, readWorkbook, writeOdsWorkbook, writeWorkbook } from './io/xlsx';
import { formatCell, formatRange, keyCol, keyRow } from './model/address';
import { clipToTsv, copyRange } from './model/clipboard';
import { SpreadsheetDocument } from './model/document';
import type { AssistantAction, EditorFile, EditorHost } from './types';
import {
  CondRuleDialog,
  FilterMenu,
  FindDialog,
  FormatCellsDialog,
  GoToDialog,
  InsertFunctionDialog,
  MessageDialog,
  NameManagerDialog,
  ShiftDialog,
  SizeDialog,
  SortDialog,
} from './view/dialogs';
import { FormulaBar } from './view/FormulaBar';
import type { Hit } from './view/geometry';
import { Grid } from './view/Grid';
import { PrintView } from './view/PrintView';
import { contentHeight, contentWidth } from './view/render';
import { sheetsRibbon } from './view/ribbon';
import { SheetTabs } from './view/SheetTabs';

export interface SheetsAppProps {
  file?: EditorFile;
  host: EditorHost;
}

const extension = (name: string) => (/\.([^.]+)$/.exec(name)?.[1] ?? '').toLowerCase();

function load(file: EditorFile | undefined): { doc: SpreadsheetDocument; error?: string } {
  if (!file || !file.data || file.data.byteLength === 0) return { doc: new SpreadsheetDocument() };
  const ext = extension(file.name);
  try {
    if (ext === 'csv' || ext === 'tsv' || ext === 'txt')
      return { doc: readDelimited(file.data, file.name) };
    if (ext === 'ods') return { doc: readOdsWorkbook(file.data) };
    return { doc: readWorkbook(file.data) };
  } catch (e) {
    return {
      doc: new SpreadsheetDocument(),
      error: `Workdeck couldn't open ${file.name}: ${e instanceof Error ? e.message : String(e)}`,
    };
  }
}

const fmtNumber = (n: number) =>
  Number.isInteger(n)
    ? n.toLocaleString()
    : Number(n.toPrecision(10)).toLocaleString(undefined, { maximumFractionDigits: 10 });

/** The Sheets editor: a spreadsheet window the desktop app mounts. */
export function SheetsApp({ file, host }: SheetsAppProps) {
  const [{ ctrl, loadError }] = useState(() => {
    const { doc, error } = load(file);
    return { ctrl: new SheetController(doc), loadError: error };
  });
  const [registry] = useState(buildRegistry);
  const [fileName, setFileName] = useState(file?.name || 'Book1.xlsx');
  const [version, setVersion] = useState(0);
  const [dialog, setDialog] = useState<DialogRequest | undefined>(
    loadError ? { kind: 'message', title: 'Workdeck Sheets', message: loadError } : undefined,
  );
  const [confirm, setConfirm] = useState<{ message: string; ok: () => void }>();
  const [backstage, setBackstage] = useState(false);
  const [backstagePage, setBackstagePage] = useState('info');
  const [palette, setPalette] = useState(false);
  const [menu, setMenu] = useState<{ x: number; y: number; items: MenuItemDef[] }>();
  const [filterMenu, setFilterMenu] = useState<{ col: number; x: number; y: number }>();
  const [printing, setPrinting] = useState(false);
  const [showAssistant, setShowAssistant] = useState(false);
  const [qat, setQat] = useState(['file.save', 'edit.undo', 'edit.redo']);
  const menuAnchor = useRef<HTMLDivElement>(null);
  const filterAnchor = useRef<HTMLDivElement>(null);
  const focusGridRef = useRef<() => void>(() => {});
  const dialogOpen = useRef(false);
  dialogOpen.current = !!dialog || !!confirm || backstage || palette;
  const doc = ctrl.doc;
  const format = extension(fileName) || 'xlsx';

  useEffect(() => ctrl.changed.on(() => setVersion((v) => v + 1)), [ctrl]);
  useEffect(() => () => ctrl.dispose(), [ctrl]);
  useEffect(() => host.setTitle(`${fileName} - Workdeck Sheets`), [host, fileName]);
  const lastDirty = useRef(false);
  useEffect(() => {
    if (doc.dirty !== lastDirty.current) {
      lastDirty.current = doc.dirty;
      host.setDirty(doc.dirty);
    }
  });

  const focusGrid = useCallback(() => focusGridRef.current(), []);

  useEffect(() => {
    host.registerSnapshot?.(() => writeWorkbook(doc, doc.sheets.indexOf(ctrl.sheet)));
  }, [host, doc, ctrl]);

  const save = useCallback(
    async (saveAs: boolean, fmt?: string) => {
      if (ctrl.edit && ctrl.commitEdit('none')) return;
      const target = fmt ?? (saveAs ? format : format);
      const data =
        target === 'csv'
          ? writeDelimited(doc, ctrl.sheet, ',')
          : target === 'tsv' || target === 'txt'
            ? writeDelimited(doc, ctrl.sheet, '\t')
            : target === 'ods'
              ? writeOdsWorkbook(doc, doc.sheets.indexOf(ctrl.sheet))
              : writeWorkbook(doc, doc.sheets.indexOf(ctrl.sheet));
      try {
        const name = await host.save(data, target === 'xlsm' ? 'xlsx' : target, {
          saveAs: saveAs || target !== format,
        });
        if (name) {
          setFileName(name);
          doc.markSaved();
          setBackstage(false);
        }
      } catch (e) {
        setDialog({
          kind: 'message',
          title: 'Save',
          message: `The file couldn't be saved: ${e instanceof Error ? e.message : String(e)}`,
        });
      }
    },
    [ctrl, doc, format, host],
  );

  const print = useCallback(() => {
    if (ctrl.edit) ctrl.commitEdit('none');
    setBackstage(false);
    setPrinting(true);
  }, [ctrl]);
  useEffect(() => {
    if (!printing) return;
    const id = setTimeout(() => {
      host.print();
      setPrinting(false);
    }, 0);
    return () => clearTimeout(id);
  }, [printing, host]);

  const autofit = useCallback(
    (axis: 'row' | 'col') => {
      const sheet = ctrl.sheet;
      const r = ctrl.activeRange;
      const canvas = typeof document !== 'undefined' ? document.createElement('canvas') : undefined;
      let mctx: CanvasRenderingContext2D | null;
      try {
        mctx = canvas?.getContext('2d') ?? null;
      } catch {
        mctx = null;
      }
      const best = new Map<number, number>();
      for (const k of sheet.cells.keys()) {
        const row = keyRow(k);
        const col = keyCol(k);
        const i = axis === 'row' ? row : col;
        if (axis === 'row' ? row < r.top || row > r.bottom : col < r.left || col > r.right)
          continue;
        const style = doc.getStyle(sheet, row, col);
        const text = doc.getDisplay(sheet, row, col).text;
        const size = mctx
          ? axis === 'col'
            ? contentWidth(mctx, style, text)
            : contentHeight(mctx, style, text, sheet.cols.size(col))
          : text.length * 7 + 8;
        best.set(i, Math.max(best.get(i) ?? 0, size));
      }
      doc.transact('AutoFit', () => {
        for (const [i, px] of best)
          doc.setAxisSize(sheet, axis, i, Math.ceil(axis === 'row' ? Math.max(20, px) : px), false);
      });
    },
    [ctrl, doc],
  );

  const writeSystemClipboard = useCallback(
    (cut: boolean) => {
      const payload = ctrl.copy(cut);
      if (!payload || typeof navigator === 'undefined' || !navigator.clipboard) return;
      try {
        if (typeof ClipboardItem !== 'undefined' && navigator.clipboard.write) {
          void navigator.clipboard
            .write([
              new ClipboardItem({
                'text/plain': new Blob([payload.text], { type: 'text/plain' }),
                'text/html': new Blob([payload.html], { type: 'text/html' }),
              }),
            ])
            .catch(() => navigator.clipboard.writeText(payload.text).catch(() => {}));
        } else void navigator.clipboard.writeText(payload.text).catch(() => {});
      } catch {
        // The internal clipboard still works.
      }
    },
    [ctrl],
  );

  const readSystemClipboard = useCallback(
    async (mode: 'all' | 'values' | 'formulas' | 'formats' | 'transpose' = 'all') => {
      let text: string | undefined;
      let html: string | undefined;
      try {
        if (navigator.clipboard?.read) {
          const items = await navigator.clipboard.read();
          for (const item of items) {
            if (item.types.includes('text/html'))
              html = await (await item.getType('text/html')).text();
            if (item.types.includes('text/plain'))
              text = await (await item.getType('text/plain')).text();
          }
        } else if (navigator.clipboard?.readText) text = await navigator.clipboard.readText();
      } catch {
        // Permission denied: fall back to the internal clipboard.
      }
      ctrl.paste(text || html ? { text, html } : undefined, mode);
    },
    [ctrl],
  );

  const [recording, setRecording] = useState<string[] | null>(null);
  const ctx = useMemo<AppCtx>(
    () => ({
      ctrl,
      open: (d) => setDialog(d),
      save: (saveAs, fmt) => void save(saveAs, fmt),
      print,
      openBackstage: (page) => {
        if (ctrl.edit) ctrl.commitEdit('none');
        setBackstagePage(page ?? 'info');
        setBackstage(true);
      },
      openPalette: () => setPalette(true),
      copyToSystem: writeSystemClipboard,
      pasteFromSystem: (mode) => void readSystemClipboard(mode),
      autofit,
      focusGrid,
      run: (id) => void registry.execute(id, ctx),
      hasMacros: !!host.macros,
      recording: !!recording,
      toggleRecording: () => {
        if (recording) {
          // Stopping offers the recorded steps as a new macro.
          ctrl.doc.recorder = undefined;
          setDialog({ kind: 'macros', recorded: recording.join('\n') + '\n' });
          setRecording(null);
        } else {
          const steps: string[] = [];
          ctrl.doc.recorder = (s) => steps.push(s);
          setRecording(steps);
        }
      },
    }),
    // A new object per version makes the command provider re-read enabled/checked state.
    [
      ctrl,
      save,
      print,
      writeSystemClipboard,
      readSystemClipboard,
      autofit,
      focusGrid,
      registry,
      version,
      host.macros,
      recording,
    ],
  );

  // Keyboard shortcuts through the command registry.
  const onKeyDown = (e: KeyboardEvent<HTMLDivElement>) => {
    if (e.defaultPrevented) return;
    const t = e.target as HTMLElement;
    if (
      t.closest(
        '.wd-dialog, .wd-dialog-backdrop, [data-wd-popover], .wd-backstage, .wd-palette, .wd-palette-backdrop',
      )
    )
      return;
    const command = registry.findByEvent(e.nativeEvent, host.platform);
    if (!command) return;
    const always = ['file.save', 'file.saveAs', 'file.print', 'app.search', 'formula.insert'];
    const isEditor = !!t.closest('[data-ws-editor]');
    const otherInput = !isEditor && /^(INPUT|TEXTAREA|SELECT)$/.test(t.tagName);
    if ((otherInput || ctrl.isEditing) && !always.includes(command.id)) return;
    // Copy/cut/paste from the grid use native clipboard events (synchronous clipboard access).
    if (isEditor && ['edit.copy', 'edit.cut', 'edit.paste'].includes(command.id)) return;
    if (!registry.isEnabled(command.id, ctx)) return;
    e.preventDefault();
    void registry.execute(command.id, ctx).then(() => ctrl.emit());
  };

  const onContextMenu = (x: number, y: number, hit: Hit) => {
    const items: MenuItemDef[] = [
      { id: 'cut', command: 'edit.cut' },
      { id: 'copy', command: 'edit.copy' },
      { id: 'paste', command: 'edit.paste' },
      { id: 'pasteValues', command: 'edit.pasteValues' },
      { type: 'separator' },
    ];
    if (hit.kind === 'colHeader') {
      items.push(
        { id: 'ic', command: 'cells.insertCols', label: 'Insert' },
        { id: 'dc', command: 'cells.deleteCols', label: 'Delete' },
        { id: 'clr', command: 'edit.clearContents' },
        { type: 'separator' },
        { id: 'fc', command: 'format.cells' },
        { id: 'cw', command: 'cells.colWidth' },
        { id: 'hide', command: 'cells.hideCols', label: 'Hide' },
        { id: 'unhide', command: 'cells.unhideCols', label: 'Unhide' },
      );
    } else if (hit.kind === 'rowHeader') {
      items.push(
        { id: 'ir', command: 'cells.insertRows', label: 'Insert' },
        { id: 'dr', command: 'cells.deleteRows', label: 'Delete' },
        { id: 'clr', command: 'edit.clearContents' },
        { type: 'separator' },
        { id: 'fc', command: 'format.cells' },
        { id: 'rh', command: 'cells.rowHeight' },
        { id: 'hide', command: 'cells.hideRows', label: 'Hide' },
        { id: 'unhide', command: 'cells.unhideRows', label: 'Unhide' },
      );
    } else {
      items.push(
        { id: 'ins', command: 'cells.insertDialog', label: 'Insert…' },
        { id: 'del', command: 'cells.deleteDialog', label: 'Delete…' },
        { id: 'clr', command: 'edit.clearContents' },
        { type: 'separator' },
        {
          id: 'filter',
          label: 'Sort',
          items: [
            { id: 'sa', command: 'data.sortAsc' },
            { id: 'sd', command: 'data.sortDesc' },
            { id: 'sc', command: 'data.sort' },
          ],
        },
        { id: 'fc', command: 'format.cells' },
        { id: 'name', command: 'formula.names', label: 'Define Name…' },
      );
    }
    setMenu({ x, y, items });
  };

  const sheet = ctrl.sheet;
  const stats = useMemo(() => ctrl.stats(), [ctrl, version]);
  const mode = ctrl.edit
    ? ctrl.pointing
      ? 'Point'
      : ctrl.edit.mode === 'edit'
        ? 'Edit'
        : 'Enter'
    : 'Ready';

  const pages: BackstagePage[] = [
    {
      id: 'info',
      ...BACKSTAGE_DEFAULTS.info,
      content: (
        <div className="wd-stack">
          <p>
            <strong>{fileName}</strong>
          </p>
          <p>
            {doc.sheets.length} sheet{doc.sheets.length === 1 ? '' : 's'} ·{' '}
            {doc.dirty ? 'Unsaved changes' : 'All changes saved'}
          </p>
        </div>
      ),
    },
    { id: 'save', ...BACKSTAGE_DEFAULTS.save, onSelect: () => void save(false) },
    {
      id: 'saveAs',
      ...BACKSTAGE_DEFAULTS.saveAs,
      content: (
        <div className="wd-stack ws-saveas">
          <Button variant="primary" onClick={() => void save(true, 'xlsx')}>
            Excel Workbook (*.xlsx)
          </Button>
          <Button onClick={() => void save(true, 'ods')}>OpenDocument Spreadsheet (*.ods)</Button>
          <Button onClick={() => void save(true, 'csv')}>
            CSV UTF-8 (Comma delimited) (*.csv)
          </Button>
          <Button onClick={() => void save(true, 'tsv')}>Text (Tab delimited) (*.tsv)</Button>
          <p className="ws-muted">CSV and text formats save only the active sheet&apos;s values.</p>
        </div>
      ),
    },
    {
      id: 'print',
      ...BACKSTAGE_DEFAULTS.print,
      content: (
        <div className="wd-stack">
          <p>Prints the used range of {sheet.name}.</p>
          <Button variant="primary" onClick={print}>
            Print
          </Button>
        </div>
      ),
    },
  ];

  const closeDialog = () => {
    setDialog(undefined);
    setTimeout(focusGrid, 0);
  };

  return (
    <CommandProvider
      registry={registry}
      ctx={ctx}
      platform={host.platform}
      revision={version}
      onRecentChange={() => {
        if (!dialogOpen.current) setTimeout(() => !dialogOpen.current && focusGrid(), 0);
      }}
    >
      <div className={`wd-app ws-app${printing ? ' is-printing' : ''}`} onKeyDown={onKeyDown}>
        <TitleBar
          documentName={fileName}
          appName="Workdeck Sheets"
          dirty={doc.dirty}
          start={
            <QuickAccessToolbar
              commands={qat}
              available={[
                'file.save',
                'edit.undo',
                'edit.redo',
                'file.print',
                'data.sortAsc',
                'data.sortDesc',
                'data.filter',
              ]}
              onChange={setQat}
            />
          }
          onOpenSearch={() => setPalette(true)}
        />
        <Ribbon definition={sheetsRibbon(ctx)} keyTips={host.platform !== 'mac'} />
        <FormulaBar
          ctrl={ctrl}
          onError={(m) => setDialog({ kind: 'message', title: 'Workdeck Sheets', message: m })}
          onInsertFunction={() => setDialog({ kind: 'function' })}
          focusGrid={focusGrid}
        />
        <div className="ws-body">
          <Grid
            ctrl={ctrl}
            onContextMenu={onContextMenu}
            onFilterButton={(col, at) => setFilterMenu({ col, x: at.x, y: at.y })}
            onError={(m) => setDialog({ kind: 'message', title: 'Workdeck Sheets', message: m })}
            focusRef={(f) => {
              focusGridRef.current = f;
            }}
          />
          {host.assistant && (
            <Assistant<AssistantAction>
              open={showAssistant}
              onOpen={() => setShowAssistant(true)}
              onClose={() => {
                setShowAssistant(false);
                focusGrid();
              }}
              ask={(request) => host.assistant!(request)}
              hint="Works on the selected cells. Write formula uses them as an example of your data."
              actions={[
                ['explainFormula', 'Explain formula'],
                ['summarize', 'Summarize data'],
              ]}
              requestActions={[
                ['writeFormula', 'Write formula'],
                ['custom', 'Ask'],
              ]}
              placeholder="Describe a formula, e.g. “Total of column B where column A is Paid”"
              source={(action) => {
                const { row, col } = ctrl.sel.active;
                if (action === 'explainFormula') {
                  const text = doc.getEditText(ctrl.sheet, row, col);
                  return text.startsWith('=') ? { text } : 'Select a cell with a formula first.';
                }
                const range = doc.clipToUsed(ctrl.sheet, ctrl.activeRange);
                const tsv = range ? clipToTsv(copyRange(doc, ctrl.sheet, range)) : '';
                if (!tsv.trim() && action === 'summarize')
                  return 'Select some cells with data first.';
                return { text: tsv.trim() ? `Cells ${formatRange(range!)}:\n${tsv}` : '' };
              }}
              uses={(action) =>
                action === 'writeFormula' || action === 'custom'
                  ? [
                      {
                        label: `Put in ${formatCell(ctrl.sel.active.row, ctrl.sel.active.col)}`,
                        run: (result) => {
                          const { row, col } = ctrl.sel.active;
                          // Models sometimes wrap a formula in code fences despite the prompt.
                          const text = result.trim().replace(/^`{1,3}\w*\s*|\s*`{1,3}$/g, '');
                          const error = doc.enterText(ctrl.sheet, row, col, text);
                          if (error)
                            setDialog({
                              kind: 'message',
                              title: 'Workdeck Sheets',
                              message: error,
                            });
                          else focusGrid();
                        },
                      },
                    ]
                  : []
              }
            />
          )}
        </div>
        <SheetTabs
          ctrl={ctrl}
          onError={(m) => setDialog({ kind: 'message', title: 'Rename Sheet', message: m })}
          onConfirm={(message, ok) => setConfirm({ message, ok })}
        />
        <StatusBar
          left={
            <>
              <StatusBarItem>{mode}</StatusBarItem>
              {doc.calcMode === 'manual' && <StatusBarItem>Calculate</StatusBarItem>}
              {ctrl.painter && <StatusBarItem>Format Painter: click cells to apply</StatusBarItem>}
              {ctrl.clip && !ctrl.edit && (
                <StatusBarItem>Select destination and press Enter or choose Paste</StatusBarItem>
              )}
            </>
          }
          right={
            stats.count > 1 ? (
              <>
                {stats.average !== undefined && (
                  <StatusBarItem>Average: {fmtNumber(stats.average)}</StatusBarItem>
                )}
                <StatusBarItem>Count: {stats.count}</StatusBarItem>
                {stats.numericCount > 0 && (
                  <StatusBarItem>Sum: {fmtNumber(stats.sum)}</StatusBarItem>
                )}
              </>
            ) : undefined
          }
          zoom={{ value: ctrl.zoom, onChange: (z) => ctrl.setZoom(z) }}
        />
        <Backstage
          open={backstage}
          title="Workdeck Sheets"
          pages={pages}
          selected={backstagePage}
          onSelect={setBackstagePage}
          onClose={() => setBackstage(false)}
        />
        <CommandPalette open={palette} onClose={() => setPalette(false)} />
        <div
          ref={menuAnchor}
          className="ws-menu-anchor"
          style={{ left: menu?.x ?? 0, top: menu?.y ?? 0 }}
        />
        <Menu
          items={menu?.items ?? []}
          anchor={menu ? menuAnchor.current : null}
          open={!!menu}
          onClose={() => setMenu(undefined)}
          aria-label="Cell"
        />
        <div
          ref={filterAnchor}
          className="ws-menu-anchor"
          style={{ left: filterMenu?.x ?? 0, top: filterMenu?.y ?? 0 }}
        />
        {filterMenu && sheet.filter && filterAnchor.current && (
          <FilterMenu
            ctrl={ctrl}
            col={filterMenu.col}
            anchor={filterAnchor.current}
            onClose={() => {
              setFilterMenu(undefined);
              focusGrid();
            }}
          />
        )}
        {dialog?.kind === 'formatCells' && (
          <FormatCellsDialog ctrl={ctrl} initialTab={dialog.tab} onClose={closeDialog} />
        )}
        {dialog?.kind === 'sort' && (
          <SortDialog ctrl={ctrl} range={dialog.range} onClose={closeDialog} />
        )}
        {dialog?.kind === 'find' && (
          <FindDialog ctrl={ctrl} replace={dialog.replace} onClose={closeDialog} />
        )}
        {dialog?.kind === 'goto' && <GoToDialog ctrl={ctrl} onClose={closeDialog} />}
        {dialog?.kind === 'names' && <NameManagerDialog ctrl={ctrl} onClose={closeDialog} />}
        {dialog?.kind === 'cond' && (
          <CondRuleDialog ctrl={ctrl} kind={dialog.rule} onClose={closeDialog} />
        )}
        {dialog?.kind === 'shift' && (
          <ShiftDialog ctrl={ctrl} mode={dialog.mode} onClose={closeDialog} />
        )}
        {dialog?.kind === 'size' && (
          <SizeDialog ctrl={ctrl} axis={dialog.axis} onClose={closeDialog} />
        )}
        {dialog?.kind === 'function' && <InsertFunctionDialog ctrl={ctrl} onClose={closeDialog} />}
        {dialog?.kind === 'macros' && host.macros && (
          <MacrosDialog
            ctrl={ctrl}
            library={host.macros}
            recorded={dialog.recorded}
            onClose={closeDialog}
          />
        )}
        {dialog?.kind === 'message' && (
          <MessageDialog title={dialog.title} message={dialog.message} onClose={closeDialog} />
        )}
        {confirm && (
          <MessageDialog
            title="Workdeck Sheets"
            message={confirm.message}
            onOk={confirm.ok}
            onClose={() => {
              setConfirm(undefined);
              focusGrid();
            }}
          />
        )}
        {printing && <PrintView doc={doc} sheet={sheet} />}
      </div>
    </CommandProvider>
  );
}
