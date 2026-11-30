import type { CoreProperties } from '@workdeck/formats-ooxml';
import {
  Backstage,
  BACKSTAGE_DEFAULTS,
  Button,
  CommandPalette,
  CommandProvider,
  Dialog,
  Icon,
  NumberField,
  QuickAccessToolbar,
  Ribbon,
  StatusBar,
  StatusBarItem,
  TitleBar,
  type BackstagePage,
} from '@workdeck/ui';
import { isInTable } from 'prosemirror-tables';
import type { Node } from 'prosemirror-model';
import type { EditorState, Transaction } from 'prosemirror-state';
import { EditorView } from 'prosemirror-view';
import { useCallback, useEffect, useMemo, useRef, useState, type JSX } from 'react';
import { mergeDocument, mergePreviewKey, parseMergeData, type MergeData } from './mailmerge';
import { insertImage, insertTable, markAttr, setLink } from './commands';
import { AssistantPane } from './components/AssistantPane';
import { CommentsPane } from './components/CommentsPane';
import { FindPanel } from './components/FindPanel';
import { FootnotesLayer } from './components/FootnotesLayer';
import { HeaderFooterDialog } from './components/HeaderFooterDialog';
import { createEditorState } from './editor';
import type { EditorFile, EditorHost } from './host';
import {
  loadDocument,
  type Loaded,
  SAVE_FORMATS,
  saveFormatFor,
  serializeDocument,
  type SaveFormat,
} from './io';
import { createMeasurer } from './layout/measurer';
import { PAGE_GAP_PX, paginationKey, PX_PER_PT, type PageMetrics } from './layout/pagination';
import { buildRegistry, run, type WriterCtx } from './registry';
import { writerRibbon } from './ribbon';
import { fillPageFields, schema, type HeaderFooter, type PageAttrs } from './schema';
import { trackTransaction } from './track';
import { countWords } from './wordcount';

const APP_NAME = 'Workdeck Writer';

export interface WriterAppProps {
  file?: EditorFile;
  host: EditorHost;
}

interface Initial extends Loaded {
  error?: string;
}

function load(file: EditorFile | undefined): Initial {
  try {
    return loadDocument(file?.name ?? 'Document1.docx', file?.data);
  } catch (e) {
    const empty = loadDocument('Document1.docx', undefined);
    return { ...empty, error: e instanceof Error ? e.message : String(e) };
  }
}

/** Fits a picture inside the page's text width. Sizes are points. */
function fitPicture(widthPx: number, heightPx: number, maxWidth: number) {
  let width = widthPx * 0.75;
  let height = heightPx * 0.75;
  if (width > maxWidth) {
    height *= maxWidth / width;
    width = maxWidth;
  }
  return { width: Math.round(width * 100) / 100, height: Math.round(height * 100) / 100 };
}

/** The Writer word processor: ribbon, paginated editing surface, status bar and File view. */
export function WriterApp({ file, host }: WriterAppProps): JSX.Element {
  const [initial] = useState(() => load(file));
  const [registry] = useState(buildRegistry);
  const [name, setName] = useState(file?.name || 'Document1.docx');
  const [format, setFormat] = useState<SaveFormat>(() => saveFormatFor(file?.name));
  const [coreProperties, setCoreProperties] = useState<CoreProperties>(initial.coreProperties);
  const [editorState, setEditorState] = useState<EditorState | null>(null);
  const [view, setView] = useState<EditorView | null>(null);
  const [revision, setRevision] = useState(0);
  const [dirty, setDirtyState] = useState(false);
  const [metrics, setMetrics] = useState<PageMetrics>({ pageCount: 1, currentPage: 1 });
  const [zoom, setZoom] = useState(100);
  const [spellcheck, setSpellcheck] = useState(true);
  const [showComments, setShowComments] = useState(true);
  const [showAssistant, setShowAssistant] = useState(false);
  const [mergeData, setMergeData] = useState<MergeData | null>(null);
  const [previewRecord, setPreviewRecord] = useState<number | null>(null);
  const recipientsInput = useRef<HTMLInputElement>(null);
  const [footnoteFocus, setFootnoteFocus] = useState<number | null>(null);
  const clearFootnoteFocus = useCallback(() => setFootnoteFocus(null), []);
  const [paletteOpen, setPaletteOpen] = useState(false);
  const [backstage, setBackstage] = useState<string | null>(null);
  const [find, setFind] = useState<'find' | 'replace' | null>(null);
  const [wordCountOpen, setWordCountOpen] = useState(false);
  const [headerFooterOpen, setHeaderFooterOpen] = useState<
    'header' | 'footer' | 'pageNumber' | null
  >(null);
  const [linkOpen, setLinkOpen] = useState(false);
  const [linkUrl, setLinkUrl] = useState('');
  const [tableDialog, setTableDialog] = useState({ open: false, rows: 2, cols: 3 });
  const [highlight, setHighlight] = useState('#FFFF00');
  const [color, setColor] = useState('#C00000');
  const [qat, setQat] = useState(['file.save', 'edit.undo', 'edit.redo']);
  const [status, setStatus] = useState(initial.error ? `Could not open: ${initial.error}` : '');

  const mountRef = useRef<HTMLDivElement>(null);
  const pictureInput = useRef<HTMLInputElement>(null);
  const savedDoc = useRef<Node>(initial.doc);
  const dirtyRef = useRef(false);
  const hostRef = useRef(host);
  hostRef.current = host;
  const isNew = !file?.data?.byteLength;
  const savedOnce = useRef(!isNew);

  const markDirty = useCallback((value: boolean) => {
    if (dirtyRef.current === value) return;
    dirtyRef.current = value;
    setDirtyState(value);
    hostRef.current.setDirty(value);
  }, []);

  useEffect(() => {
    host.setTitle(`${name} - ${APP_NAME}`);
  }, [host, name]);

  // Mount ProseMirror once.
  useEffect(() => {
    const mount = mountRef.current;
    if (!mount) return;
    let latest: PageMetrics = { pageCount: 1, currentPage: 1 };
    const state = createEditorState(initial.doc, {
      pagination: {
        measurer: createMeasurer,
        onMetrics: (m) => {
          if (m.pageCount === latest.pageCount && m.currentPage === latest.currentPage) return;
          latest = m;
          setMetrics(m);
        },
      },
    });
    const editor: EditorView = new EditorView(mount, {
      state,
      attributes: {
        class: 'wd-writer-text',
        spellcheck: 'true',
        'aria-label': 'Document',
        role: 'textbox',
        'aria-multiline': 'true',
      },
      dispatchTransaction(tr: Transaction) {
        if (editor.isDestroyed) return;
        // While Track Changes is on, edits become insertion/deletion marks.
        const tracked = trackTransaction(editor.state, tr, hostRef.current.userName ?? '');
        const next = editor.state.apply(tracked);
        editor.updateState(next);
        setEditorState(next);
        setRevision((r) => r + 1);
        if (tracked.docChanged) markDirty(!next.doc.eq(savedDoc.current));
      },
    });
    setView(editor);
    setEditorState(editor.state);
    editor.focus();
    return () => {
      editor.destroy();
      setView(null);
    };
  }, [initial, markDirty]);

  useEffect(() => {
    view?.setProps({
      attributes: {
        class: 'wd-writer-text',
        spellcheck: String(spellcheck),
        'aria-label': 'Document',
        role: 'textbox',
        'aria-multiline': 'true',
      },
    });
  }, [view, spellcheck]);

  // Previewing shows the chosen record's values in place of the fields.
  useEffect(() => {
    if (!view) return;
    const record = previewRecord === null ? null : (mergeData?.records[previewRecord] ?? null);
    view.dispatch(view.state.tr.setMeta(mergePreviewKey, record).setMeta('addToHistory', false));
  }, [view, mergeData, previewRecord]);

  const finishMerge = useCallback(async () => {
    if (!view || !mergeData || !hostRef.current.exportFile) return;
    const merged = mergeDocument(view.state.doc, mergeData);
    const props: CoreProperties = { ...coreProperties };
    delete props.modified;
    const stem = name.replace(/\.[^.]+$/, '');
    try {
      const saved = await hostRef.current.exportFile(
        serializeDocument(merged, 'docx', props),
        'docx',
        `${stem} (merged).docx`,
      );
      if (saved) setStatus(`Merged ${mergeData.records.length} recipients into ${saved}`);
    } catch (e) {
      setStatus(`Merge failed: ${e instanceof Error ? e.message : String(e)}`);
    }
  }, [view, mergeData, coreProperties, name]);

  const onRecipients = (input: HTMLInputElement) => {
    const picked = input.files?.[0];
    input.value = '';
    if (!picked) return;
    void picked.arrayBuffer().then((buffer) => {
      try {
        const data = parseMergeData(picked.name, new Uint8Array(buffer));
        setMergeData(data);
        setPreviewRecord(null);
        setStatus(`${data.records.length} recipients from ${picked.name}`);
      } catch (e) {
        setStatus(`Could not use ${picked.name}: ${e instanceof Error ? e.message : String(e)}`);
      }
    });
  };

  const save = useCallback(
    async (saveAs: boolean, as?: SaveFormat) => {
      if (!view) return;
      const target = as ?? format;
      // The writer stamps a fresh modified date.
      const props: CoreProperties = { ...coreProperties };
      delete props.modified;
      try {
        const doc = view.state.doc;
        const data = serializeDocument(doc, target, props, initial.original);
        const saved = await hostRef.current.save(data, target, {
          saveAs: saveAs || !savedOnce.current,
        });
        if (saved === undefined) return;
        savedOnce.current = true;
        savedDoc.current = doc;
        setName(saved);
        setFormat(saveFormatFor(saved));
        markDirty(!view.state.doc.eq(doc));
        setStatus(`Saved ${saved}`);
        setBackstage(null);
      } catch (e) {
        setStatus(`Save failed: ${e instanceof Error ? e.message : String(e)}`);
      }
    },
    [view, format, coreProperties, markDirty, initial],
  );

  useEffect(() => {
    if (!view) return;
    hostRef.current.registerSnapshot?.(() => {
      const props: CoreProperties = { ...coreProperties };
      delete props.modified;
      return serializeDocument(view.state.doc, 'docx', props, initial.original);
    });
  }, [view, coreProperties, initial]);

  const docAttrs = editorState?.doc.attrs ?? schema.topNodeType.create().attrs;
  const page = docAttrs as PageAttrs;
  const contentWidth = page.pageWidth - page.marginLeft - page.marginRight;

  const ctx = useMemo<WriterCtx>(
    () => ({
      editor: view,
      save: (saveAs) => void save(saveAs),
      print: () => hostRef.current.print(),
      openBackstage: (p = 'info') => setBackstage(p),
      openPalette: () => setPaletteOpen(true),
      openFind: (mode) => setFind(mode),
      openWordCount: () => setWordCountOpen(true),
      openHeaderFooter: (focus) => setHeaderFooterOpen(focus),
      pageOf: (pos) =>
        1 + (paginationKey.getState(view!.state)?.breaks.filter((b) => b.pos <= pos).length ?? 0),
      openLink: () => {
        const href = view ? markAttr(view.state, schema.marks.link!, 'href') : undefined;
        setLinkUrl(typeof href === 'string' ? href : 'https://');
        setLinkOpen(true);
      },
      pickPicture: () => pictureInput.current?.click(),
      openTableDialog: () => setTableDialog((d) => ({ ...d, open: true })),
      spellcheck,
      setSpellcheck,
      zoom,
      setZoom,
      userName: host.userName ?? '',
      showComments,
      setShowComments,
      editFootnote: setFootnoteFocus,
      hasAssistant: !!host.assistant,
      showAssistant,
      setShowAssistant,
      mergeData,
      pickRecipients: () => recipientsInput.current?.click(),
      previewRecord,
      setPreviewRecord,
      finishMerge: () => void finishMerge(),
      canExport: !!host.exportFile,
    }),
    // editorState is a dependency so command-bound controls re-read their state.
    [
      view,
      save,
      spellcheck,
      zoom,
      editorState,
      host.userName,
      host.assistant,
      showComments,
      showAssistant,
      mergeData,
      previewRecord,
    ],
  );

  const currentDoc = editorState?.doc;
  const counts = useMemo(() => (currentDoc ? countWords(currentDoc) : null), [currentDoc]);
  const selection = editorState?.selection;
  const selectedWords =
    editorState && selection && !selection.empty
      ? countWords(editorState.doc, selection.from, selection.to).words
      : null;

  const onPicture = (input: HTMLInputElement) => {
    const picked = input.files?.[0];
    input.value = '';
    if (!picked || !view) return;
    const reader = new FileReader();
    reader.onload = () => {
      const src = String(reader.result);
      const img = new Image();
      img.onload = () => {
        const size = fitPicture(img.naturalWidth || 96, img.naturalHeight || 96, contentWidth);
        run(ctx, insertImage({ src, ...size, alt: picked.name.replace(/\.[^.]+$/, '') }));
      };
      img.onerror = () => setStatus(`Could not read ${picked.name} as a picture.`);
      img.src = src;
    };
    reader.readAsDataURL(picked);
  };

  const scale = zoom / 100;
  const pageWidthPx = page.pageWidth * PX_PER_PT;
  const pageHeightPx = page.pageHeight * PX_PER_PT;
  const stackHeight = metrics.pageCount * (pageHeightPx + PAGE_GAP_PX) - PAGE_GAP_PX;

  const pages: BackstagePage[] = [
    {
      id: 'info',
      ...BACKSTAGE_DEFAULTS.info,
      content: (
        <div className="wd-writer-info">
          <label className="wd-field">
            <span className="wd-field-label">Title</span>
            <input
              className="wd-input"
              value={coreProperties.title ?? ''}
              placeholder="Add a title"
              onChange={(e) => {
                setCoreProperties((p) => ({ ...p, title: e.target.value }));
                markDirty(true);
              }}
            />
          </label>
          <dl className="wd-writer-props">
            <dt>File</dt>
            <dd>{name}</dd>
            {coreProperties.creator && (
              <>
                <dt>Author</dt>
                <dd>{coreProperties.creator}</dd>
              </>
            )}
            <dt>Pages</dt>
            <dd>{metrics.pageCount}</dd>
            <dt>Words</dt>
            <dd>{counts?.words ?? 0}</dd>
            <dt>Characters</dt>
            <dd>{counts?.characters ?? 0}</dd>
            {coreProperties.modified && (
              <>
                <dt>Last modified</dt>
                <dd>{new Date(coreProperties.modified).toLocaleString()}</dd>
              </>
            )}
          </dl>
        </div>
      ),
    },
    { id: 'save', ...BACKSTAGE_DEFAULTS.save, onSelect: () => void save(false) },
    {
      id: 'saveAs',
      ...BACKSTAGE_DEFAULTS.saveAs,
      content: (
        <div className="wd-stack">
          {SAVE_FORMATS.map((f) => (
            <Button key={f.format} icon="save" onClick={() => void save(true, f.format)}>
              {f.label}
            </Button>
          ))}
        </div>
      ),
    },
    {
      id: 'print',
      ...BACKSTAGE_DEFAULTS.print,
      content: (
        <Button variant="primary" icon="print" onClick={() => hostRef.current.print()}>
          Print
        </Button>
      ),
    },
    {
      id: 'export',
      ...BACKSTAGE_DEFAULTS.export,
      content: (
        <div className="wd-stack">
          <Button variant="primary" icon="export" onClick={() => hostRef.current.print()}>
            Export as PDF
          </Button>
          <p>Choose &ldquo;Save as PDF&rdquo; as the printer to create a PDF document.</p>
        </div>
      ),
    },
  ];

  const ribbon = editorState
    ? writerRibbon(ctx, editorState, {
        highlight,
        color,
        setHighlight,
        setColor,
        inTable: isInTable(editorState),
      })
    : { tabs: [] };

  return (
    <CommandProvider
      registry={registry}
      ctx={ctx}
      platform={host.platform}
      handleShortcuts
      revision={revision}
    >
      <div className="wd-app wd-writer">
        <style>{`@media print { @page { size: ${page.pageWidth}pt ${page.pageHeight}pt; margin: ${page.marginTop}pt ${page.marginRight}pt ${page.marginBottom}pt ${page.marginLeft}pt; } }`}</style>
        <TitleBar
          documentName={name}
          appName={APP_NAME}
          dirty={dirty}
          start={
            <QuickAccessToolbar
              commands={qat}
              available={['file.save', 'edit.undo', 'edit.redo', 'file.print', 'review.spelling']}
              onChange={setQat}
            />
          }
          onOpenSearch={() => setPaletteOpen(true)}
        />
        <Ribbon definition={ribbon} />
        <div className="wd-writer-body">
          {find && (
            <FindPanel
              view={view}
              mode={find}
              onModeChange={setFind}
              onClose={() => setFind(null)}
              revision={revision}
            />
          )}
          {/* Focusable so keyboard users can scroll the pages (axe: scrollable-region-focusable). */}
          <main className="wd-writer-canvas" aria-label="Pages" tabIndex={0}>
            <div
              className="wd-writer-zoom"
              style={{ width: pageWidthPx * scale, height: stackHeight * scale }}
            >
              <div
                className="wd-writer-stack"
                style={{
                  width: pageWidthPx,
                  transform: scale === 1 ? undefined : `scale(${scale})`,
                }}
              >
                <div className="wd-writer-pages" aria-hidden="true">
                  {Array.from({ length: metrics.pageCount }, (_, i) => (
                    <div
                      key={i}
                      className="wd-writer-page"
                      style={{ top: i * (pageHeightPx + PAGE_GAP_PX), height: pageHeightPx }}
                    >
                      {(['header', 'footer'] as const).map((kind) => {
                        const value = docAttrs[kind] as HeaderFooter | null;
                        if (!value) return null;
                        return (
                          <div
                            key={kind}
                            className={`wd-writer-hf wd-writer-hf--${kind}`}
                            style={{
                              left: page.marginLeft * PX_PER_PT,
                              right: page.marginRight * PX_PER_PT,
                              // Word's default header/footer distance: half an inch from the edge.
                              [kind === 'header' ? 'top' : 'bottom']: 36 * PX_PER_PT,
                              textAlign: value.align ?? 'left',
                            }}
                          >
                            {fillPageFields(value.text, i + 1, metrics.pageCount)}
                          </div>
                        );
                      })}
                    </div>
                  ))}
                </div>
                <div
                  ref={mountRef}
                  className="wd-writer-mount"
                  style={{
                    paddingLeft: page.marginLeft * PX_PER_PT,
                    paddingRight: page.marginRight * PX_PER_PT,
                    ['--wd-page-margin-top' as string]: `${page.marginTop * PX_PER_PT}px`,
                    ['--wd-page-margin-bottom' as string]: `${page.marginBottom * PX_PER_PT}px`,
                  }}
                />
                <FootnotesLayer
                  view={view}
                  revision={revision}
                  pageOf={ctx.pageOf}
                  pitch={pageHeightPx + PAGE_GAP_PX}
                  pageHeight={pageHeightPx}
                  marginLeft={page.marginLeft * PX_PER_PT}
                  marginRight={page.marginRight * PX_PER_PT}
                  marginBottom={page.marginBottom * PX_PER_PT}
                  focus={footnoteFocus}
                  onFocused={clearFootnoteFocus}
                />
              </div>
            </div>
          </main>
          {host.assistant && !showAssistant && (
            <button
              type="button"
              className="wd-assistant-fab"
              aria-label="Ask the assistant"
              title="Ask the assistant"
              onClick={() => setShowAssistant(true)}
            >
              <Icon name="sparkle" size={22} />
            </button>
          )}
          {host.assistant && (
            <AssistantPane
              view={view}
              open={showAssistant}
              onClose={() => {
                setShowAssistant(false);
                view?.focus();
              }}
              assistant={(request) => hostRef.current.assistant!(request)}
            />
          )}
          <CommentsPane
            view={view}
            open={showComments}
            onClose={() => {
              setShowComments(false);
              view?.focus();
            }}
            revision={revision}
          />
        </div>
        <StatusBar
          left={
            <>
              <StatusBarItem title="Page number in document">
                Page {metrics.currentPage} of {metrics.pageCount}
              </StatusBarItem>
              <StatusBarItem onClick={() => setWordCountOpen(true)} title="Word Count">
                {selectedWords !== null
                  ? `${selectedWords} of ${counts?.words ?? 0} words`
                  : `${counts?.words ?? 0} words`}
              </StatusBarItem>
              {status && <StatusBarItem>{status}</StatusBarItem>}
            </>
          }
          views={{
            value: 'print',
            onChange: () => undefined,
            views: [{ id: 'print', label: 'Print Layout', icon: 'printLayout' }],
          }}
          zoom={{ value: zoom, onChange: setZoom }}
        />
        <input
          ref={recipientsInput}
          type="file"
          accept=".csv,.tsv,.txt,.xlsx"
          hidden
          aria-hidden="true"
          data-testid="recipients-input"
          onChange={(e) => onRecipients(e.currentTarget)}
        />
        <input
          ref={pictureInput}
          type="file"
          accept="image/png,image/jpeg,image/gif,image/bmp,image/webp,image/svg+xml"
          hidden
          aria-hidden="true"
          onChange={(e) => onPicture(e.currentTarget)}
        />
        <Backstage
          open={backstage !== null}
          title={APP_NAME}
          pages={pages}
          selected={backstage ?? 'info'}
          onSelect={setBackstage}
          onClose={() => {
            setBackstage(null);
            view?.focus();
          }}
        />
        <CommandPalette open={paletteOpen} onClose={() => setPaletteOpen(false)} />
        <HeaderFooterDialog
          open={headerFooterOpen}
          header={docAttrs.header as HeaderFooter | null}
          footer={docAttrs.footer as HeaderFooter | null}
          onClose={() => {
            setHeaderFooterOpen(null);
            view?.focus();
          }}
          onApply={(header, footer) => {
            if (view) {
              view.dispatch(
                view.state.tr.setDocAttribute('header', header).setDocAttribute('footer', footer),
              );
            }
          }}
        />
        <Dialog
          open={wordCountOpen}
          title="Word Count"
          onClose={() => setWordCountOpen(false)}
          footer={<Button onClick={() => setWordCountOpen(false)}>Close</Button>}
          width={320}
        >
          <table className="wd-writer-counts">
            <tbody>
              <tr>
                <th>Pages</th>
                <td>{metrics.pageCount}</td>
              </tr>
              <tr>
                <th>Words</th>
                <td>{counts?.words ?? 0}</td>
              </tr>
              <tr>
                <th>Characters (no spaces)</th>
                <td>{counts?.charactersNoSpaces ?? 0}</td>
              </tr>
              <tr>
                <th>Characters (with spaces)</th>
                <td>{counts?.characters ?? 0}</td>
              </tr>
              <tr>
                <th>Paragraphs</th>
                <td>{counts?.paragraphs ?? 0}</td>
              </tr>
            </tbody>
          </table>
        </Dialog>
        <Dialog
          open={linkOpen}
          title="Insert Hyperlink"
          okLabel="OK"
          onClose={() => {
            setLinkOpen(false);
            view?.focus();
          }}
          onOk={() => run(ctx, setLink(linkUrl.trim() || null))}
          width={420}
        >
          <label className="wd-field">
            <span className="wd-field-label">Address</span>
            <input
              className="wd-input"
              value={linkUrl}
              onChange={(e) => setLinkUrl(e.target.value)}
            />
          </label>
          <p className="wd-writer-hint">Leave the address empty to remove the link.</p>
        </Dialog>
        <Dialog
          open={tableDialog.open}
          title="Insert Table"
          onClose={() => setTableDialog((d) => ({ ...d, open: false }))}
          onOk={() => run(ctx, insertTable(tableDialog.rows, tableDialog.cols))}
          width={300}
        >
          <div className="wd-stack">
            <NumberField
              label="Number of columns"
              min={1}
              max={63}
              step={1}
              value={tableDialog.cols}
              onChange={(cols) => setTableDialog((d) => ({ ...d, cols }))}
            />
            <NumberField
              label="Number of rows"
              min={1}
              max={500}
              step={1}
              value={tableDialog.rows}
              onChange={(rows) => setTableDialog((d) => ({ ...d, rows }))}
            />
          </div>
        </Dialog>
      </div>
    </CommandProvider>
  );
}
