import { LayoutEngine, type Layout, type TextMeasurer } from '@workdeck/writer-layout';
import { Plugin, PluginKey } from 'prosemirror-state';
import { Decoration, DecorationSet, type EditorView } from 'prosemirror-view';
import type { PageAttrs } from '../schema';
import { DocumentAdapter, type BlockAnchor } from './adapter';

/**
 * Print Layout on top of a continuous ProseMirror view.
 *
 * The layout engine paginates the document (with the browser's own text measurement) and says
 * where each page starts: a block, or a line inside a paragraph. A spacer widget is placed at
 * each of those positions. After every view update the spacers are sized from the real DOM so
 * the next page's content starts exactly at that page's top margin, which keeps the editor's
 * text aligned with the page rectangles drawn behind it even where DOM and engine metrics
 * differ slightly.
 */

/** Grey gap between pages, in CSS px. */
export const PAGE_GAP_PX = 16;
export const PX_PER_PT = 4 / 3;

export interface PageBreakAt {
  /** Index of the page that starts here (1 = second page). */
  page: number;
  pos: number;
  /** True when the page starts mid-paragraph (a line of a split paragraph). */
  inline: boolean;
}

export interface PaginationState {
  breaks: PageBreakAt[];
  /** Pages according to the layout engine. */
  pageCount: number;
}

export const paginationKey = new PluginKey<PaginationState>('wd-pagination');

/** Converts engine page starts into document positions. */
export function pageBreaks(layout: Layout, anchors: BlockAnchor[]): PageBreakAt[] {
  const out: PageBreakAt[] = [];
  const seen = new Set<number>();
  layout.pages.forEach((page, index) => {
    if (index === 0) return;
    const token = page.start;
    const anchor = anchors[token.block];
    if (!anchor) return;
    let at: PageBreakAt | undefined;
    if (anchor.kind === 'paragraph') {
      at =
        token.line === 0 || token.offset === 0
          ? { page: index, pos: anchor.anchor, inline: false }
          : { page: index, pos: anchor.contentStart + token.offset, inline: true };
    } else if (anchor.kind === 'pageBreak' || token.row === 0) {
      at = { page: index, pos: anchor.anchor, inline: false };
    }
    // A table continuing mid-way on the next page is not split visually yet.
    if (at && !seen.has(at.pos)) {
      seen.add(at.pos);
      out.push(at);
    }
  });
  return out;
}

export interface PageMetrics {
  pageCount: number;
  /** 1-based page holding the selection head. */
  currentPage: number;
}

export interface PaginationOptions {
  measurer: () => TextMeasurer;
  /** Reported after every view update. */
  onMetrics?(metrics: PageMetrics): void;
  /** Delay before re-paginating after an edit. */
  delay?: number;
}

function pitchPx(page: PageAttrs): number {
  return page.pageHeight * PX_PER_PT + PAGE_GAP_PX;
}

function spacer(page: number, inline: boolean): HTMLElement {
  const el = document.createElement('span');
  el.className = inline ? 'wd-page-spacer wd-page-spacer--inline' : 'wd-page-spacer';
  el.dataset.page = String(page);
  el.contentEditable = 'false';
  el.setAttribute('aria-hidden', 'true');
  return el;
}

/** Sizes spacers so each page's content starts at its top margin. Returns the page count. */
export function sizeSpacers(view: EditorView): number {
  const root = view.dom as HTMLElement;
  const page = view.state.doc.attrs as PageAttrs;
  const pitch = pitchPx(page);
  const margin = page.marginTop * PX_PER_PT;
  const rootRect = root.getBoundingClientRect();
  const scale = root.offsetHeight ? rootRect.height / root.offsetHeight : 1;
  if (!scale) return 1;
  let last = 0;
  // Reading a rect after resizing the previous spacer reflows, so each top is current.
  for (const el of root.querySelectorAll<HTMLElement>('.wd-page-spacer')) {
    const top = (el.getBoundingClientRect().top - rootRect.top) / scale;
    const target = Math.max(Number(el.dataset.page) || 1, last + 1, Math.floor(top / pitch) + 1);
    const height = Math.max(0, target * pitch + margin - top);
    if (Math.abs(height - el.offsetHeight) > 0.25) el.style.height = `${height}px`;
    last = target;
  }
  // Where the text ends (not the element height, which is held at the page count).
  const end = root.lastElementChild?.getBoundingClientRect().bottom ?? rootRect.top;
  const content = (end - rootRect.top) / scale;
  return Math.max(last + 1, Math.floor(content / pitch) + 1);
}

function currentPage(view: EditorView, pageCount: number): number {
  const page = view.state.doc.attrs as PageAttrs;
  try {
    const root = view.dom as HTMLElement;
    const rootRect = root.getBoundingClientRect();
    const scale = root.offsetHeight ? rootRect.height / root.offsetHeight : 1;
    const coords = view.coordsAtPos(view.state.selection.head);
    const y = (coords.top - rootRect.top) / (scale || 1);
    return Math.min(pageCount, Math.max(1, Math.floor(y / pitchPx(page)) + 1));
  } catch {
    return 1;
  }
}

export function paginationPlugin(options: PaginationOptions): Plugin<PaginationState> {
  let engine: LayoutEngine | null = null;
  const adapter = new DocumentAdapter();
  return new Plugin<PaginationState>({
    key: paginationKey,
    state: {
      init: () => ({ breaks: [], pageCount: 1 }),
      apply(tr, prev) {
        const meta = tr.getMeta(paginationKey) as PaginationState | undefined;
        if (meta) return meta;
        if (!tr.docChanged) return prev;
        return {
          pageCount: prev.pageCount,
          breaks: prev.breaks.map((b) => ({ ...b, pos: tr.mapping.map(b.pos, -1) })),
        };
      },
    },
    props: {
      decorations(state) {
        const { breaks } = paginationKey.getState(state)!;
        if (!breaks.length) return null;
        return DecorationSet.create(
          state.doc,
          breaks
            .filter((b) => b.pos >= 0 && b.pos <= state.doc.content.size)
            .map((b) =>
              Decoration.widget(b.pos, () => spacer(b.page, b.inline), {
                side: -1,
                key: `wd-page-${b.page}-${b.inline ? 'i' : 'b'}`,
                ignoreSelection: true,
              }),
            ),
        );
      },
    },
    view(view) {
      let timer: ReturnType<typeof setTimeout> | undefined;
      let destroyed = false;
      const paginate = () => {
        timer = undefined;
        if (destroyed) return;
        engine ??= new LayoutEngine({ measurer: options.measurer() });
        const { layout, anchors } = adapter.adapt(view.state.doc);
        const result = engine.layout(layout);
        const next: PaginationState = {
          breaks: pageBreaks(result, anchors),
          pageCount: result.pages.length,
        };
        const prev = paginationKey.getState(view.state)!;
        if (JSON.stringify(prev) !== JSON.stringify(next)) {
          view.dispatch(view.state.tr.setMeta(paginationKey, next).setMeta('addToHistory', false));
        } else report();
      };
      const schedule = (delay = options.delay ?? 120) => {
        if (timer !== undefined) clearTimeout(timer);
        timer = setTimeout(paginate, delay);
      };
      const report = () => {
        const pageCount = sizeSpacers(view);
        (view.dom as HTMLElement).style.minHeight =
          `${pageCount * pitchPx(view.state.doc.attrs as PageAttrs) - PAGE_GAP_PX}px`;
        options.onMetrics?.({ pageCount, currentPage: currentPage(view, pageCount) });
      };
      schedule(0);
      // Re-measure once web fonts are ready: cached widths may have used a fallback font.
      void document.fonts?.ready.then(() => {
        if (destroyed) return;
        engine = null;
        schedule(0);
      });
      return {
        update(view, prevState) {
          if (view.state.doc !== prevState.doc) {
            if (view.state.doc.attrs !== prevState.doc.attrs) engine = null;
            schedule();
          }
          report();
        },
        destroy() {
          destroyed = true;
          if (timer !== undefined) clearTimeout(timer);
        },
      };
    },
  });
}
