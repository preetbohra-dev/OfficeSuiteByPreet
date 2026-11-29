import { Emitter } from '@workdeck/core';
import type { Box } from '../model/geometry';
import { addShapes, cloneShapes, createImage, createPresentation, getShape } from '../model/ops';
import { DeckStore, MediaStore } from '../model/store';
import type { Presentation, Shape } from '../model/types';
import { exportOdp, exportPptx, importOdp, importPptx } from '../pptx/convert';
import type { EditorFile, EditorHost } from '../host';

export type ViewMode = 'normal' | 'sorter' | 'notes';

export interface EditingTarget {
  shapeId: string;
  /** Table cell being edited, `[row, column]`. */
  cell?: [number, number];
}

export interface UiState {
  view: ViewMode;
  /** Percent, or `null` to fit the slide to the window. */
  zoom: number | null;
  /** Zoom the canvas currently shows (fit or explicit). */
  effectiveZoom: number;
  editing: EditingTarget | null;
  /** Selected slides in the rail / sorter (the current slide is always included). */
  slideIds: string[];
  show: { from: number; presenter: boolean } | null;
  backstage: boolean;
  backstagePage: string;
  palette: boolean;
  tableDialog: boolean;
  printing: boolean;
  status: string;
  error: string | null;
}

/** API the in-place text editor exposes while it is active. */
export interface TextEditorApi {
  /** Runs a document.execCommand-style inline format on the current selection. */
  inline(command: 'bold' | 'italic' | 'underline' | 'strikeThrough'): void;
  setFontSize(size: number): void;
  setFontName(font: string): void;
  setColor(color: string | null): void;
  paragraph(patch: { align?: string; bullet?: string; levelDelta?: number }): void;
  /** Writes the DOM back into the model. */
  commit(): void;
}

const DEFAULT_UI: UiState = {
  view: 'normal',
  zoom: null,
  effectiveZoom: 100,
  editing: null,
  slideIds: [],
  show: null,
  backstage: false,
  backstagePage: 'info',
  palette: false,
  tableDialog: false,
  printing: false,
  status: 'Ready',
  error: null,
};

/**
 * Everything a command needs: the document store, the host, view state and the text
 * editor while one is active. One instance per mounted SlidesApp.
 */
export class SlidesController {
  readonly store: DeckStore;
  ui: UiState = { ...DEFAULT_UI };
  readonly uiChanged = new Emitter<void>();
  uiVersion = 0;
  fileName: string;
  textEditor: TextEditorApi | null = null;
  private clipboard: Shape[] = [];
  private pasteCount = 0;
  /** Set by the app: opens the picture file chooser. */
  pickPicture: () => void = () => {};

  constructor(
    readonly host: EditorHost,
    file?: EditorFile,
  ) {
    let deck: Presentation | undefined;
    const media = new MediaStore();
    let error: string | null = null;
    if (file?.data && file.data.length > 0) {
      try {
        deck = /\.odp$/i.test(file.name)
          ? importOdp(file.data, media)
          : importPptx(file.data, media);
      } catch (e) {
        error = `Workdeck could not open ${file.name}: ${e instanceof Error ? e.message : String(e)}`;
      }
    }
    this.store = new DeckStore(deck ?? createPresentation(), media);
    this.fileName = file?.name || 'Presentation1';
    this.ui.error = error;
    this.ui.slideIds = this.store.selection.slideId ? [this.store.selection.slideId] : [];
  }

  setUi(patch: Partial<UiState>): void {
    this.ui = { ...this.ui, ...patch };
    this.uiVersion += 1;
    this.uiChanged.emit();
  }

  get deck(): Presentation {
    return this.store.deck;
  }

  get selectedShapes(): Shape[] {
    const slide = this.store.currentSlide;
    if (!slide) return [];
    return this.store.selection.shapeIds
      .map((id) => getShape(slide, id))
      .filter((s): s is Shape => !!s);
  }

  get hasSelection(): boolean {
    return this.store.selection.shapeIds.length > 0;
  }

  /** Slides acted on by slide commands: the rail selection, else the current slide. */
  get targetSlideIds(): string[] {
    const ids = this.ui.slideIds.filter((id) => this.deck.slides.some((s) => s.id === id));
    if (ids.length) return ids;
    const current = this.store.currentSlide?.id;
    return current ? [current] : [];
  }

  selectSlide(id: string, extend: 'none' | 'toggle' | 'range' = 'none'): void {
    this.stopEditing();
    let slideIds = [id];
    if (extend === 'toggle') {
      slideIds = this.ui.slideIds.includes(id)
        ? this.ui.slideIds.filter((s) => s !== id)
        : [...this.ui.slideIds, id];
      if (!slideIds.length) slideIds = [id];
    } else if (extend === 'range') {
      const slides = this.deck.slides;
      const from = slides.findIndex((s) => s.id === this.store.selection.slideId);
      const to = slides.findIndex((s) => s.id === id);
      const [a, b] = from < to ? [from, to] : [to, from];
      slideIds = slides.slice(Math.max(0, a), b + 1).map((s) => s.id);
    }
    this.store.select({ slideId: id, shapeIds: [] });
    this.setUi({ slideIds });
  }

  selectShapes(ids: string[]): void {
    if (this.ui.editing && !ids.includes(this.ui.editing.shapeId)) this.stopEditing();
    this.store.select({ shapeIds: ids });
  }

  startEditing(target: EditingTarget): void {
    this.store.select({ shapeIds: [target.shapeId] });
    this.setUi({ editing: target });
  }

  stopEditing(): void {
    if (!this.ui.editing) return;
    this.textEditor?.commit();
    this.textEditor = null;
    this.setUi({ editing: null });
  }

  // -------------------------------------------------------------------------------------------
  // Clipboard (in-app; shapes keep their formatting)

  copy(): boolean {
    const shapes = this.selectedShapes;
    if (!shapes.length) return false;
    this.clipboard = structuredClone(shapes);
    this.pasteCount = 0;
    return true;
  }

  cut(): void {
    if (!this.copy()) return;
    const ids = this.store.selection.shapeIds;
    this.store.applySlide('Cut', (slide) => {
      slide.shapes = slide.shapes.filter((s) => !ids.includes(s.id));
      slide.animations = slide.animations.filter((a) => !ids.includes(a.shapeId));
    });
    this.store.select({ shapeIds: [] });
  }

  get canPaste(): boolean {
    return this.clipboard.length > 0;
  }

  paste(): void {
    if (!this.clipboard.length) return;
    this.pasteCount += 1;
    const copies = cloneShapes(this.clipboard, 12 * this.pasteCount);
    this.store.applySlide('Paste', (slide) => addShapes(slide, copies));
    this.store.select({ shapeIds: copies.map((c) => c.id) });
  }

  duplicateShapes(): void {
    const shapes = this.selectedShapes;
    if (!shapes.length) return;
    const copies = cloneShapes(shapes, 12);
    this.store.applySlide('Duplicate', (slide) => addShapes(slide, copies));
    this.store.select({ shapeIds: copies.map((c) => c.id) });
  }

  // -------------------------------------------------------------------------------------------
  // Insert

  /** Centre of the slide for a new w × h object. */
  centred(w: number, h: number): Box {
    const { width, height } = this.deck.size;
    return { x: (width - w) / 2, y: (height - h) / 2, w, h };
  }

  insertShapes(label: string, shapes: Shape[]): void {
    this.stopEditing();
    if (!this.store.currentSlide) return;
    this.store.applySlide(label, (slide) => addShapes(slide, shapes));
    this.store.select({ shapeIds: shapes.map((s) => s.id) });
  }

  async insertPictureFile(file: File): Promise<void> {
    const data = new Uint8Array(await file.arrayBuffer());
    const mime = file.type || 'image/png';
    const id = this.store.media.add(data, mime);
    const url = this.store.media.url(id)!;
    const size = await imageSize(url);
    const { width, height } = this.deck.size;
    const k = Math.min(1, (width * 0.6) / size.w, (height * 0.6) / size.h);
    const box = this.centred(size.w * k, size.h * k);
    this.insertShapes('Insert Picture', [createImage(id, box, file.name)]);
  }

  // -------------------------------------------------------------------------------------------
  // Files

  exportBytes(): Uint8Array {
    return exportPptx(this.deck, this.store.media);
  }

  /** The format the file saves back to: .odp files stay .odp, everything else is .pptx. */
  get format(): 'pptx' | 'odp' {
    return /\.odp$/i.test(this.fileName) ? 'odp' : 'pptx';
  }

  async save(saveAs: boolean, as: 'pptx' | 'odp' = this.format): Promise<void> {
    this.stopEditing();
    try {
      const data = as === 'odp' ? exportOdp(this.deck, this.store.media) : this.exportBytes();
      const name = await this.host.save(data, as, { saveAs: saveAs || as !== this.format });
      if (name === undefined) return;
      this.fileName = name;
      this.store.markSaved();
      this.host.setTitle(this.title);
      this.host.setDirty(false);
      this.setUi({ status: `Saved ${name}`, backstage: false });
    } catch (e) {
      this.setUi({ error: `Could not save: ${e instanceof Error ? e.message : String(e)}` });
    }
  }

  exportPdf(): void {
    this.stopEditing();
    this.setUi({ printing: true, backstage: false });
    // Give React a frame to render the print pages before the host prints.
    const run = () => {
      this.host.print();
      this.setUi({ status: 'Sent to print / PDF' });
    };
    if (typeof requestAnimationFrame === 'function')
      requestAnimationFrame(() => setTimeout(run, 50));
    else run();
  }

  get title(): string {
    return `${this.fileName} - Workdeck Slides`;
  }

  startShow(fromCurrent: boolean): void {
    this.stopEditing();
    const index = fromCurrent
      ? Math.max(
          0,
          this.deck.slides.findIndex((s) => s.id === this.store.currentSlide?.id),
        )
      : 0;
    if (!this.deck.slides.length) return;
    this.setUi({ show: { from: index, presenter: false }, backstage: false });
  }
}

function imageSize(url: string): Promise<{ w: number; h: number }> {
  return new Promise((resolve) => {
    if (typeof Image === 'undefined') return resolve({ w: 320, h: 240 });
    const img = new Image();
    const done = (w: number, h: number) => resolve({ w: w || 320, h: h || 240 });
    img.onload = () => done(img.naturalWidth * 0.75, img.naturalHeight * 0.75);
    img.onerror = () => done(320, 240);
    img.src = url;
    // jsdom never loads images.
    setTimeout(() => done(320, 240), 1500);
  });
}
