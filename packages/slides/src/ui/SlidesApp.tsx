import { useCallback, useEffect, useMemo, useRef, useState, useSyncExternalStore } from 'react';
import { createPortal } from 'react-dom';
import {
  Assistant,
  Backstage,
  BACKSTAGE_DEFAULTS,
  Button,
  CommandPalette,
  CommandProvider,
  Dialog,
  NumberField,
  QuickAccessToolbar,
  Ribbon,
  StatusBar,
  StatusBarItem,
  TitleBar,
  type BackstagePage,
} from '@workdeck/ui';
import type { AssistantAction, EditorFile, EditorHost } from '../host';
import { createPresentation, getShape, plainText, textBodies } from '../model/ops';
import { THEMES } from '../model/themes';
import { SlideView } from '../render/SlideView';
import { buildRegistry, insertTable, TEXT_EDITING_COMMANDS } from './commands';
import { Canvas } from './Canvas';
import { ContextMenu, type ContextMenuState } from './ContextMenu';
import { SlidesController } from './controller';
import { slidesIcon } from './icons';
import { slidesRibbon } from './ribbon';
import { SlideList } from './SlideRail';
import { SlideShow } from './SlideShow';

export interface SlidesAppProps {
  file?: EditorFile;
  host: EditorHost;
}

/** Commands that still run from a plain text field such as the notes pane. */
const ALWAYS_COMMANDS = [
  'file.save',
  'file.saveAs',
  'show.fromBeginning',
  'show.fromCurrent',
  'app.search',
];

function isTextInput(target: EventTarget | null): boolean {
  const el = target as HTMLElement | null;
  if (!el || !el.tagName) return false;
  return el.isContentEditable || ['INPUT', 'TEXTAREA', 'SELECT'].includes(el.tagName);
}

function NotesEditor({
  ctl,
  slideId,
  notes,
  className,
}: {
  ctl: SlidesController;
  slideId: string;
  notes: string;
  className: string;
}) {
  return (
    <textarea
      className={className}
      aria-label="Speaker notes"
      placeholder="Click to add notes"
      value={notes}
      onChange={(e) => {
        const value = e.target.value;
        ctl.store.apply(
          'Notes',
          (d) => {
            const s = d.slides.find((x) => x.id === slideId);
            if (s) s.notes = value;
          },
          `notes:${slideId}`,
        );
      }}
    />
  );
}

/** Workdeck Slides: a complete presentation editor window. */
export function SlidesApp({ file, host }: SlidesAppProps) {
  const [ctl] = useState(() => new SlidesController(host, file));
  useEffect(() => host.registerSnapshot?.(() => ctl.exportBytes()), [ctl, host]);
  const openAudience = useMemo(
    () => (host.openAudienceWindow ? () => host.openAudienceWindow!() : undefined),
    [host],
  );
  const [registry] = useState(buildRegistry);
  const storeVersion = useSyncExternalStore(
    useCallback((fn: () => void) => ctl.store.changed.on(fn), [ctl]),
    () => ctl.store.version,
  );
  const uiVersion = useSyncExternalStore(
    useCallback((fn: () => void) => ctl.uiChanged.on(fn), [ctl]),
    () => ctl.uiVersion,
  );
  const [tab, setTab] = useState('home');
  const [menu, setMenu] = useState<ContextMenuState | null>(null);
  const [notesOpen, setNotesOpen] = useState(true);
  const [showAssistant, setShowAssistant] = useState(false);
  const [tableSize, setTableSize] = useState({ rows: 3, cols: 3 });
  const fileInput = useRef<HTMLInputElement>(null);
  const ui = ctl.ui;
  const deck = ctl.store.deck;
  const slide = ctl.store.currentSlide;
  const index = slide ? deck.slides.indexOf(slide) : -1;

  ctl.pickPicture = () => fileInput.current?.click();

  useEffect(() => {
    host.setTitle(ctl.title);
  }, [ctl, host]);

  const dirty = ctl.store.dirty;
  useEffect(() => {
    host.setDirty(dirty);
  }, [host, dirty]);

  // Shortcuts: while typing only formatting/file commands run; the rest go to the editor.
  useEffect(() => {
    const onKeyDown = (event: KeyboardEvent) => {
      if (event.defaultPrevented || ctl.ui.show || ctl.ui.backstage || ctl.ui.palette) return;
      const command = registry.findByEvent(event, host.platform);
      if (!command) return;
      if (isTextInput(event.target)) {
        const allowed = ctl.textEditor
          ? TEXT_EDITING_COMMANDS.has(command.id)
          : ALWAYS_COMMANDS.includes(command.id);
        if (!allowed) return;
      }
      if (!registry.isEnabled(command.id, ctl)) return;
      event.preventDefault();
      void registry.execute(command.id, ctl);
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [ctl, registry, host.platform]);

  const definition = useMemo(
    () => slidesRibbon(ctl, deck),
    // Ribbon state follows the document, selection and view.
    [ctl, deck, storeVersion, uiVersion],
  );

  const pages: BackstagePage[] = [
    {
      id: 'info',
      ...BACKSTAGE_DEFAULTS.info,
      content: (
        <div className="wd-stack wd-sl-backstage">
          <p>
            <strong>{ctl.fileName}</strong>
          </p>
          <p>
            {deck.slides.length} slide{deck.slides.length === 1 ? '' : 's'} ·{' '}
            {deck.size.width / deck.size.height > 1.5 ? 'Widescreen (16:9)' : 'Standard (4:3)'} ·
            Theme {deck.theme.name}
          </p>
          {dirty && <p>There are unsaved changes.</p>}
        </div>
      ),
    },
    {
      id: 'new',
      ...BACKSTAGE_DEFAULTS.new,
      content: (
        <div className="wd-sl-backstage-themes">
          {THEMES.map((t) => (
            <button
              key={t.id}
              type="button"
              className="wd-sl-backstage-theme"
              onClick={() => {
                ctl.store.apply('New Presentation', (d) => {
                  const fresh = createPresentation({ size: d.size, theme: t });
                  d.slides = fresh.slides;
                  d.theme = fresh.theme;
                });
                ctl.selectSlide(ctl.store.deck.slides[0]!.id);
                ctl.setUi({ backstage: false });
              }}
            >
              <span
                style={{
                  background: t.colors.lt1,
                  color: t.colors.dk1,
                  fontFamily: `'${t.majorFont}'`,
                }}
              >
                {t.name}
              </span>
            </button>
          ))}
        </div>
      ),
    },
    { id: 'save', ...BACKSTAGE_DEFAULTS.save, onSelect: () => void ctl.save(false) },
    {
      id: 'saveAs',
      ...BACKSTAGE_DEFAULTS.saveAs,
      content: (
        <div className="wd-stack">
          <p>Save a copy as a PowerPoint or OpenDocument presentation.</p>
          <Button variant="primary" onClick={() => void ctl.save(true, 'pptx')}>
            Save As PowerPoint (.pptx)…
          </Button>
          <Button onClick={() => void ctl.save(true, 'odp')}>
            Save As OpenDocument Presentation (.odp)…
          </Button>
        </div>
      ),
    },
    {
      id: 'print',
      ...BACKSTAGE_DEFAULTS.print,
      content: (
        <div className="wd-stack">
          <p>Prints one slide per page.</p>
          <Button variant="primary" onClick={() => ctl.exportPdf()}>
            Print…
          </Button>
        </div>
      ),
    },
    {
      id: 'export',
      ...BACKSTAGE_DEFAULTS.export,
      content: (
        <div className="wd-stack">
          <p>Create a PDF with one slide per page. Choose “Save as PDF” in the print dialog.</p>
          <Button variant="primary" onClick={() => ctl.exportPdf()}>
            Export to PDF
          </Button>
        </div>
      ),
    },
  ];

  const views = [
    { id: 'normal', label: 'Normal', icon: slidesIcon('normal', 16) },
    { id: 'sorter', label: 'Slide Sorter', icon: slidesIcon('sorter', 16) },
    { id: 'notes', label: 'Notes Page', icon: slidesIcon('notesPage', 16) },
  ];

  const printSlides = deck.slides.filter((s) => !s.hidden);

  return (
    <CommandProvider
      registry={registry}
      ctx={ctl}
      platform={host.platform}
      revision={storeVersion + uiVersion}
    >
      <div className="wd-app wd-sl-app">
        <TitleBar
          documentName={ctl.fileName}
          appName="Workdeck Slides"
          dirty={dirty}
          start={
            <QuickAccessToolbar
              commands={['file.save', 'edit.undo', 'edit.redo', 'show.fromBeginning']}
              icons={{ 'show.fromBeginning': slidesIcon('play', 16) }}
            />
          }
          onOpenSearch={() => ctl.setUi({ palette: true })}
        />
        <Ribbon
          definition={definition}
          selectedTab={tab}
          onSelectTab={setTab}
          keyTips={host.platform === 'windows'}
        />
        {ui.error && (
          <div className="wd-sl-error" role="alert">
            {ui.error}
            <button type="button" aria-label="Dismiss" onClick={() => ctl.setUi({ error: null })}>
              ×
            </button>
          </div>
        )}
        <div className="wd-sl-body">
          {ui.view === 'normal' && (
            <>
              <nav className="wd-sl-rail" aria-label="Slide thumbnails">
                <SlideList
                  ctl={ctl}
                  deck={deck}
                  currentId={slide?.id}
                  selectedIds={ui.slideIds}
                  variant="rail"
                  onContextMenu={setMenu}
                />
              </nav>
              <main className="wd-sl-main" aria-label="Slide">
                <Canvas
                  ctl={ctl}
                  deck={deck}
                  slide={slide}
                  selection={ctl.store.selection.shapeIds}
                  zoom={ui.zoom}
                  showAnimationOrder={tab === 'animations'}
                  onContextMenu={setMenu}
                />
                {notesOpen && slide && (
                  <NotesEditor
                    ctl={ctl}
                    slideId={slide.id}
                    notes={slide.notes}
                    className="wd-sl-notes"
                  />
                )}
              </main>
            </>
          )}
          {ui.view === 'sorter' && (
            <main className="wd-sl-sorter" aria-label="Slide Sorter">
              <SlideList
                ctl={ctl}
                deck={deck}
                currentId={slide?.id}
                selectedIds={ui.slideIds}
                variant="sorter"
                thumbWidth={Math.round(2.2 * (ui.zoom ?? 100))}
                onContextMenu={setMenu}
              />
            </main>
          )}
          {ui.view === 'notes' && (
            <main className="wd-sl-notes-view" aria-label="Notes Page">
              {slide && (
                <div className="wd-sl-notes-page" style={{ zoom: (ui.zoom ?? 100) / 100 }}>
                  <div
                    className="wd-sl-notes-page-slide"
                    style={{ aspectRatio: `${deck.size.width} / ${deck.size.height}` }}
                  >
                    <SlideView
                      slide={slide}
                      deck={deck}
                      media={ctl.store.media}
                      label={`Slide ${index + 1}`}
                    />
                  </div>
                  <NotesEditor
                    ctl={ctl}
                    slideId={slide.id}
                    notes={slide.notes}
                    className="wd-sl-notes-page-text"
                  />
                </div>
              )}
            </main>
          )}
          {host.assistant && slide && (
            <Assistant<AssistantAction>
              open={showAssistant}
              onOpen={() => setShowAssistant(true)}
              onClose={() => setShowAssistant(false)}
              ask={(request) => host.assistant!(request)}
              hint="Works on the selected shapes, or the whole slide when nothing is selected."
              actions={[
                ['improve', 'Improve writing'],
                ['shorter', 'Make shorter'],
                ['fix', 'Fix spelling & grammar'],
                ['summarize', 'Summarize'],
              ]}
              requestActions={[['custom', 'Ask']]}
              placeholder="Ask anything, e.g. “Turn this into three bullet points”"
              source={(action) => {
                const shapes = ctl.hasSelection ? ctl.selectedShapes : slide.shapes;
                const text = shapes
                  .flatMap(textBodies)
                  .map(plainText)
                  .filter((t) => t.trim())
                  .join('\n\n');
                if (!text && action !== 'custom') return 'This slide has no text to work on.';
                return { text };
              }}
              uses={() => {
                const [only, ...rest] = ctl.selectedShapes;
                const uses = [
                  {
                    label: 'Add to notes',
                    run: (result: string) =>
                      ctl.store.applySlide('Assistant', (s) => {
                        s.notes = s.notes.trim() ? `${s.notes}\n\n${result}` : result;
                      }),
                  },
                ];
                if (only?.type === 'shape' && !rest.length) {
                  uses.unshift({
                    label: 'Replace text',
                    run: (result) => {
                      ctl.stopEditing();
                      ctl.store.applySlide('Assistant', (s) => {
                        const shape = getShape(s, only.id);
                        if (shape?.type !== 'shape') return;
                        // Keeps the first paragraph's look for the new text.
                        const { runs, ...format } = shape.text?.paragraphs[0] ?? { runs: [] };
                        const look = runs[0] ?? { text: '' };
                        shape.text = {
                          ...(shape.text ?? { paragraphs: [] }),
                          paragraphs: result.split(/\r?\n/).map((line) => ({
                            ...format,
                            runs: line ? [{ ...look, text: line }] : [],
                          })),
                        };
                      });
                    },
                  });
                }
                return uses;
              }}
            />
          )}
        </div>
        <StatusBar
          left={
            <>
              <StatusBarItem>
                {slide ? `Slide ${index + 1} of ${deck.slides.length}` : 'No slides'}
              </StatusBarItem>
              <StatusBarItem>{ui.status}</StatusBarItem>
            </>
          }
          right={
            <StatusBarItem
              onClick={() => setNotesOpen((o) => !o)}
              title="Show or hide the notes pane"
            >
              {slidesIcon('notes', 14)} Notes
            </StatusBarItem>
          }
          views={{
            value: ui.view,
            onChange: (v) => {
              ctl.stopEditing();
              ctl.setUi({ view: v as typeof ui.view });
            },
            views,
          }}
          zoom={{
            value: ui.effectiveZoom,
            onChange: (z) => ctl.setUi({ zoom: z, effectiveZoom: z }),
            onPercentClick: () => ctl.setUi({ zoom: null }),
          }}
        />
        <input
          ref={fileInput}
          type="file"
          accept="image/png,image/jpeg,image/gif,image/bmp,image/webp,image/svg+xml"
          hidden
          aria-hidden="true"
          onChange={(e) => {
            const f = e.target.files?.[0];
            e.target.value = '';
            if (f) void ctl.insertPictureFile(f);
          }}
        />
        <Backstage
          open={ui.backstage}
          title="Workdeck Slides"
          pages={pages}
          selected={ui.backstagePage}
          onSelect={(id) => ctl.setUi({ backstagePage: id })}
          onClose={() => ctl.setUi({ backstage: false })}
        />
        <CommandPalette open={ui.palette} onClose={() => ctl.setUi({ palette: false })} />
        <Dialog
          open={ui.tableDialog}
          title="Insert Table"
          onClose={() => ctl.setUi({ tableDialog: false })}
          onOk={() => {
            ctl.setUi({ tableDialog: false });
            insertTable(ctl, tableSize.rows, tableSize.cols);
          }}
          width={300}
        >
          <div className="wd-stack">
            <NumberField
              label="Number of columns"
              min={1}
              max={20}
              step={1}
              value={tableSize.cols}
              onChange={(cols) => setTableSize((t) => ({ ...t, cols }))}
            />
            <NumberField
              label="Number of rows"
              min={1}
              max={40}
              step={1}
              value={tableSize.rows}
              onChange={(rows) => setTableSize((t) => ({ ...t, rows }))}
            />
          </div>
        </Dialog>
        <ContextMenu menu={menu} onClose={() => setMenu(null)} />
        {ui.show && (
          <SlideShow
            deck={deck}
            media={ctl.store.media}
            from={ui.show.from}
            presenter={ui.show.presenter}
            onPresenterChange={(presenter) => ctl.setUi({ show: { ...ctl.ui.show!, presenter } })}
            onExit={() => ctl.setUi({ show: null })}
            openAudience={openAudience}
          />
        )}
      </div>
      {ui.printing &&
        typeof document !== 'undefined' &&
        createPortal(
          <div className="wd-sl-print" aria-hidden="true">
            <style>{`@page { size: ${deck.size.width}pt ${deck.size.height}pt; margin: 0; }`}</style>
            {printSlides.map((s, i) => (
              <div
                key={s.id}
                className="wd-sl-print-page"
                style={{ width: `${deck.size.width}pt`, height: `${deck.size.height}pt` }}
              >
                <SlideView slide={s} deck={deck} media={ctl.store.media} label={`Slide ${i + 1}`} />
              </div>
            ))}
          </div>,
          document.body,
        )}
    </CommandProvider>
  );
}
