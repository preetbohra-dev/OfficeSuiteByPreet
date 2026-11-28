import { Emitter, UndoManager, type UndoStep } from '@workdeck/core';
import { getSlide, newId } from './ops';
import type { Presentation, Slide } from './types';

export interface MediaItem {
  data: Uint8Array;
  mime: string;
  /** Cached data URL for rendering. */
  url?: string;
}

/** Append-only store for image bytes and preserved file content (never part of undo). */
export class MediaStore {
  private items = new Map<string, MediaItem>();
  private payloads = new Map<string, unknown>();

  add(data: Uint8Array, mime: string): string {
    const id = newId('media');
    this.items.set(id, { data, mime });
    return id;
  }

  get(id: string): MediaItem | undefined {
    return this.items.get(id);
  }

  url(id: string): string | undefined {
    const item = this.items.get(id);
    if (!item) return undefined;
    item.url ??= `data:${item.mime};base64,${toBase64(item.data)}`;
    return item.url;
  }

  addPayload(value: unknown): string {
    const id = newId('payload');
    this.payloads.set(id, value);
    return id;
  }

  payload<T>(id: string): T | undefined {
    return this.payloads.get(id) as T | undefined;
  }
}

function toBase64(bytes: Uint8Array): string {
  let binary = '';
  const chunk = 0x8000;
  for (let i = 0; i < bytes.length; i += chunk) {
    binary += String.fromCharCode(...bytes.subarray(i, i + chunk));
  }
  return btoa(binary);
}

export interface Selection {
  slideId: string | undefined;
  shapeIds: string[];
}

interface Step extends UndoStep {
  key?: string;
  at: number;
  after: Presentation;
}

/**
 * Holds the presentation, the selection and undo history. Every edit goes through
 * `apply`, which clones the presentation, runs the mutation and records a step.
 */
export class DeckStore {
  deck: Presentation;
  selection: Selection;
  readonly undo = new UndoManager();
  readonly changed = new Emitter<void>();
  private saved: Presentation;
  /** Bumped on every change so React can subscribe with useSyncExternalStore. */
  version = 0;

  constructor(
    deck: Presentation,
    readonly media = new MediaStore(),
  ) {
    this.deck = deck;
    this.saved = deck;
    this.selection = { slideId: deck.slides[0]?.id, shapeIds: [] };
  }

  get dirty(): boolean {
    return this.deck !== this.saved;
  }

  markSaved(): void {
    this.saved = this.deck;
    this.emit();
  }

  get currentSlide(): Slide | undefined {
    const id = this.selection.slideId;
    return this.deck.slides.find((s) => s.id === id) ?? this.deck.slides[0];
  }

  /**
   * Runs `fn` on a copy of the presentation and records it as one undo step. Steps with the
   * same `mergeKey` within a second merge (nudging, typing).
   */
  apply<T>(label: string, fn: (draft: Presentation) => T, mergeKey?: string): T {
    const before = this.deck;
    const draft = structuredClone(before);
    const result = fn(draft);
    this.deck = draft;
    const selectionBefore = { ...this.selection };
    const step: Step = {
      label,
      key: mergeKey,
      at: Date.now(),
      after: draft,
      undo: () => {
        this.deck = before;
        this.selection = selectionBefore;
        this.fixSelection();
        this.emit();
      },
      redo: () => {
        this.deck = step.after;
        this.fixSelection();
        this.emit();
      },
      merge: (next) => {
        const n = next as Step;
        if (!step.key || n.key !== step.key || n.at - step.at > 1000) return false;
        step.after = n.after;
        step.at = n.at;
        return true;
      },
    };
    this.undo.push(step);
    this.fixSelection();
    this.emit();
    return result;
  }

  /** Mutates the current slide (no-op without one). */
  applySlide<T>(label: string, fn: (slide: Slide, draft: Presentation) => T, mergeKey?: string) {
    const id = this.currentSlide?.id;
    if (!id) return undefined;
    return this.apply(label, (draft) => fn(getSlide(draft, id), draft), mergeKey);
  }

  /** Replaces the whole presentation (open a file), clearing history. */
  load(deck: Presentation): void {
    this.deck = deck;
    this.saved = deck;
    this.selection = { slideId: deck.slides[0]?.id, shapeIds: [] };
    this.undo.clear();
    this.emit();
  }

  select(selection: Partial<Selection>): void {
    this.selection = { ...this.selection, ...selection };
    this.fixSelection();
    this.emit();
  }

  private fixSelection(): void {
    const slides = this.deck.slides;
    let slide = slides.find((s) => s.id === this.selection.slideId);
    if (!slide) {
      slide = slides[0];
      this.selection = { slideId: slide?.id, shapeIds: [] };
    }
    const present = new Set(slide?.shapes.map((s) => s.id));
    if (this.selection.shapeIds.some((id) => !present.has(id))) {
      this.selection = {
        ...this.selection,
        shapeIds: this.selection.shapeIds.filter((id) => present.has(id)),
      };
    }
  }

  private emit(): void {
    this.version += 1;
    this.changed.emit();
  }
}
