import type {
  BreakToken,
  CellRef,
  Fragment,
  Layout,
  LineFragment,
  Page,
  Rect,
  RelayoutResult,
} from './layout';
import { greedyLineBreaker, layoutParagraph } from './lines';
import type { GlyphRun, LineBreaker, LineLayout, ParagraphEnv, ParagraphLayout } from './lines';
import { cssFont, resolveFont } from './measure';
import type { TextMeasurer } from './measure';
import { resolvePageSetup, resolveParagraphStyle } from './model';
import type {
  Block,
  FieldInline,
  LayoutDocument,
  Margins,
  Paragraph,
  ResolvedPageSetup,
  Section,
  Table,
} from './model';
import { EPSILON, inchToPt } from './units';

export interface LayoutEngineOptions {
  measurer: TextMeasurer;
  /** Defaults to greedy first-fit. */
  lineBreaker?: LineBreaker;
}

/**
 * Describes an edit for {@link LayoutEngine.relayout}, in new-document block
 * indices: blocks `from..to` (inclusive) changed or were inserted, and
 * `delta` blocks were inserted (positive) or removed (negative) there.
 * Section properties and headers/footers must be unchanged.
 */
export interface RelayoutChange {
  from: number;
  to?: number;
  delta?: number;
}

interface FlowBlock {
  block: Block;
  section: number;
}

interface SectionGeom {
  setup: ResolvedPageSetup;
  colCount: number;
  gap: number;
  colWidth: number;
  left: number;
  usesNumPages: boolean;
}

interface CellLine {
  line: LineLayout;
  para: number;
  lineIndex: number;
  /** Top of the line relative to the cell's content box. */
  y: number;
}

interface CellLayout {
  x: number;
  width: number;
  lines: CellLine[];
  contentHeight: number;
}

interface RowLayout {
  cells: CellLayout[];
  height: number;
  exact: boolean;
}

interface TableLayout {
  rows: RowLayout[];
  margins: Margins;
  /** Leading header rows that repeat (0 when every row is a header). */
  headerCount: number;
  headerHeight: number;
}

interface RowPiece {
  starts: number[];
  ends: number[];
  shifts: number[];
  height: number;
  complete: boolean;
  progressed: boolean;
}

interface State {
  section: number;
  geom: SectionGeom;
  page: Page;
  column: number;
  y: number;
  regionTop: number;
  bottom: number;
  maxY: number;
  colEmpty: boolean;
  pageEmpty: boolean;
  suppress: boolean;
  colSerial: number;
  /** Height taken from the bottom of the page by footnotes, separator included. */
  notes: number;
}

/** Space above a page's first footnote, where Word draws the separator line. */
export const FOOTNOTE_SEPARATOR = 12;

interface Snapshot {
  pagesLen: number;
  fragLen: number;
  state: State;
}

interface Resume {
  line: number;
  row: number;
  cellLines?: number[];
}

type TokenBase = Omit<BreakToken, 'suppressSpaceBefore'>;

type FieldText = (field: FieldInline['field']) => string;

class SyncSignal {
  constructor(readonly oldIndex: number) {}
}

const DEFAULT_CELL_MARGINS: Margins = { top: 0, bottom: 0, left: 5.4, right: 5.4 };

const token = (block: number, line = 0, offset = 0, row = 0, cellLines?: number[]): TokenBase =>
  cellLines
    ? { block, line, offset, row, cellLines: [...cellLines] }
    : { block, line, offset, row };

function tokenKey(t: BreakToken, block: number, section: number, number: number): string {
  return `${block}|${t.line}|${t.row}|${t.cellLines?.join(',') ?? ''}|${t.suppressSpaceBefore ? 1 : 0}|${section}|${number}`;
}

const rectEq = (a: Rect, b: Rect): boolean =>
  Math.abs(a.x - b.x) < EPSILON &&
  Math.abs(a.y - b.y) < EPSILON &&
  Math.abs(a.width - b.width) < EPSILON &&
  Math.abs(a.height - b.height) < EPSILON;

function blocksUseNumPages(blocks: Block[] | undefined): boolean {
  if (!blocks) return false;
  const paraUses = (p: Paragraph): boolean =>
    p.content.some((i) => i.type === 'field' && i.field === 'numPages');
  return blocks.some((b) =>
    b.type === 'paragraph'
      ? paraUses(b)
      : b.type === 'table' && b.rows.some((r) => r.cells.some((c) => c.blocks.some(paraUses))),
  );
}

function isKeepWithNext(block: Block | undefined): boolean {
  return block?.type === 'paragraph' && !!block.style?.keepWithNext;
}

/**
 * Paginated layout engine. Holds per-paragraph line caches keyed by block
 * object identity, so unchanged blocks are never re-measured.
 */
export class LayoutEngine {
  readonly measurer: TextMeasurer;
  readonly lineBreaker: LineBreaker;
  private readonly paraCache = new WeakMap<
    Paragraph,
    { width: number; env: string; layout: ParagraphLayout }
  >();
  private readonly tableCache = new WeakMap<Table, { env: string; layout: TableLayout }>();

  constructor(options: LayoutEngineOptions) {
    this.measurer = options.measurer;
    this.lineBreaker = options.lineBreaker ?? greedyLineBreaker;
  }

  /** Lays out the whole document. */
  layout(doc: LayoutDocument): Layout {
    const run = new Run(this, doc, 1);
    run.start(0, 0, token(0), false);
    return { pages: run.finish(null).pages };
  }

  /**
   * Re-lays out from the page containing the first changed block and stops
   * as soon as a new page starts exactly where an old page started (same
   * block, line/row, section, page number and body area); the remaining old
   * pages are reused with block indices shifted by `delta`.
   */
  relayout(doc: LayoutDocument, previous: Layout, change: RelayoutChange): RelayoutResult {
    const delta = change.delta ?? 0;
    const from = Math.max(0, change.from);
    const to = Math.max(change.to ?? from, from + delta - 1);
    const old = previous.pages;
    const flow = flatten(doc);
    for (let b = from; b <= to && b < flow.length; b++) this.invalidate(flow[b]!.block);

    // Earlier keep-with-next paragraphs may move because of the change.
    let chainStart = Math.min(from, flow.length);
    while (chainStart > 0 && isKeepWithNext(flow[chainStart - 1]?.block)) chainStart--;

    let p = 0;
    for (let q = 0; q < old.length; q++) {
      const s = old[q]!.start;
      const atBlockStart = s.line === 0 && s.row === 0 && !s.cellLines;
      if (s.block < chainStart || (s.block === chainStart && atBlockStart)) p = q;
      else break;
    }
    // If the block now starts on a fresh page only because it did not fit
    // (keep-lines-together, orphan control, keep chain), a smaller version
    // may fit on the previous page.
    const s0 = old[p]?.start;
    if (p > 0 && s0 && s0.block === chainStart && s0.line === 0 && s0.row === 0) p--;
    const startPage = old[p];
    if (!startPage) {
      const layout = this.layout(doc);
      return {
        layout,
        changedPages: layout.pages.map((_, i) => i),
        firstRelaidPage: 0,
        reusedPages: 0,
      };
    }

    const run = new Run(this, doc, old.length);
    run.pages = old.slice(0, p);
    const keys = new Map<string, number>();
    for (let q = p + 1; q < old.length; q++) {
      const page = old[q]!;
      const block = page.start.block + delta;
      if (block > to) keys.set(tokenKey(page.start, block, page.section, page.number), q);
    }
    run.sync = { keys, old };
    const s = startPage.start;
    const { suppressSpaceBefore, ...base } = s;
    let syncedAt: number | null = null;
    try {
      run.start(startPage.section, s.block, base, suppressSpaceBefore, {
        line: s.line,
        row: s.row,
        ...(s.cellLines ? { cellLines: s.cellLines } : {}),
      });
    } catch (e) {
      if (!(e instanceof SyncSignal)) throw e;
      syncedAt = e.oldIndex;
    }
    const relaidEnd = run.pages.length;
    if (syncedAt !== null) {
      for (let q = syncedAt; q < old.length; q++) {
        run.pages.push(shiftPage(old[q]!, run.pages.length, delta));
      }
    }
    const { pages, rebuilt } = run.finish(old.length);
    const changed = new Set<number>(rebuilt);
    for (let i = p; i < relaidEnd; i++) changed.add(i);
    return {
      layout: { pages },
      changedPages: [...changed].sort((a, b) => a - b),
      firstRelaidPage: p,
      reusedPages: syncedAt === null ? 0 : old.length - syncedAt,
    };
  }

  /** Drops cached measurements for a block (call when mutating blocks in place). */
  invalidate(block: Block): void {
    if (block.type === 'paragraph') this.paraCache.delete(block);
    else if (block.type === 'table') {
      this.tableCache.delete(block);
      for (const r of block.rows)
        for (const c of r.cells) for (const p of c.blocks) this.paraCache.delete(p);
    }
  }

  /** @internal */
  paragraphLayout(
    para: Paragraph,
    width: number,
    env: ParagraphEnv,
    envKey: string,
  ): ParagraphLayout {
    const hit = this.paraCache.get(para);
    if (hit && hit.width === width && hit.env === envKey) return hit.layout;
    const layout = layoutParagraph(para, width, env);
    this.paraCache.set(para, { width, env: envKey, layout });
    return layout;
  }

  /** @internal */
  cachedTable(table: Table, envKey: string, build: () => TableLayout): TableLayout {
    const hit = this.tableCache.get(table);
    if (hit && hit.env === envKey) return hit.layout;
    const layout = build();
    this.tableCache.set(table, { env: envKey, layout });
    return layout;
  }
}

/** Convenience wrapper: one-off full layout. */
export function layoutDocument(doc: LayoutDocument, measurer: TextMeasurer): Layout {
  return new LayoutEngine({ measurer }).layout(doc);
}

function flatten(doc: LayoutDocument): FlowBlock[] {
  const flow: FlowBlock[] = [];
  doc.sections.forEach((s, section) => {
    for (const block of s.blocks) flow.push({ block, section });
  });
  return flow;
}

function shiftPage(old: Page, index: number, delta: number): Page {
  if (delta === 0) return old.index === index ? old : { ...old, index };
  return {
    ...old,
    index,
    start: { ...old.start, block: old.start.block + delta },
    fragments: old.fragments.map((f) => ({ ...f, block: f.block + delta })),
  };
}

/** One pagination pass (full, or partial for incremental relayout). */
class Run {
  pages: Page[] = [];
  sync: { keys: Map<string, number>; old: Page[] } | null = null;
  private readonly sections: Section[];
  private readonly flow: FlowBlock[];
  private readonly geoms: SectionGeom[];
  private readonly env: ParagraphEnv;
  private readonly envKey: string;
  private readonly locFirst: number[] = [];
  private readonly locLast: number[] = [];
  private tentative = 0;
  private s!: State;

  constructor(
    private readonly engine: LayoutEngine,
    private readonly doc: LayoutDocument,
    private readonly numPagesGuess: number,
  ) {
    this.sections = doc.sections.length ? doc.sections : [{ blocks: [] }];
    this.flow = flatten(doc);
    const tab = doc.defaultTabStop ?? inchToPt(0.5);
    this.env = {
      measurer: engine.measurer,
      breaker: engine.lineBreaker,
      baseFont: doc.defaultFont,
      defaultTabStop: tab,
    };
    this.envKey = `${cssFont(resolveFont(doc.defaultFont))}|${tab}`;
    this.geoms = this.sections.map((sec) => {
      const setup = resolvePageSetup(sec);
      const colCount = Math.max(1, Math.floor(sec.columns?.count ?? 1));
      const gap = colCount > 1 ? (sec.columns?.gap ?? inchToPt(0.5)) : 0;
      return {
        setup,
        colCount,
        gap,
        colWidth: Math.max(1, (setup.contentWidth - gap * (colCount - 1)) / colCount),
        left: setup.margins.left,
        usesNumPages: [sec.header, sec.footer, sec.firstPageHeader, sec.firstPageFooter].some(
          blocksUseNumPages,
        ),
      };
    });
  }

  start(
    section: number,
    fromBlock: number,
    tok: TokenBase,
    suppress: boolean,
    resume?: Resume,
  ): void {
    this.newPage(section, tok, suppress);
    const r = resume && (resume.line > 0 || resume.row > 0 || resume.cellLines) ? resume : null;
    for (let b = fromBlock; b < this.flow.length; b++) {
      const fb = this.flow[b]!;
      if (fb.section !== this.s.section) this.sectionBreak(fb.section, b);
      this.placeBlock(b, b === fromBlock ? r : null, true);
    }
  }

  /** Resolves NUMPAGES in headers/footers now that the page count is known. */
  finish(previousCount: number | null): { pages: Page[]; rebuilt: number[] } {
    const total = this.pages.length;
    const rebuilt: number[] = [];
    const builtWith = previousCount ?? this.numPagesGuess;
    if (total !== builtWith) {
      for (let i = 0; i < total; i++) {
        const page = this.pages[i]!;
        if (!this.geoms[page.section]?.usesNumPages) continue;
        const first = i === 0 || this.pages[i - 1]!.section !== page.section;
        const decor = this.decorate(page.section, page.number, first, total);
        this.pages[i] = { ...page, header: decor.header, footer: decor.footer };
        rebuilt.push(i);
      }
    }
    return { pages: this.pages, rebuilt };
  }

  // ---- pages, columns, sections -------------------------------------------

  private decorate(
    section: number,
    number: number,
    first: boolean,
    numPages: number,
  ): { header: Fragment[]; footer: Fragment[]; body: Rect } {
    const sec = this.sections[section]!;
    const { setup } = this.geoms[section]!;
    const fieldText: FieldText = (f) => String(f === 'page' ? number : numPages);
    const headerBlocks = (first && sec.firstPageHeader) || sec.header || [];
    const footerBlocks = (first && sec.firstPageFooter) || sec.footer || [];
    const left = setup.margins.left;
    const header = this.layoutStatic(
      headerBlocks,
      'header',
      left,
      setup.headerDistance,
      setup.contentWidth,
      fieldText,
    );
    const footer = this.layoutStatic(
      footerBlocks,
      'footer',
      left,
      0,
      setup.contentWidth,
      fieldText,
    );
    const footerTop = setup.height - setup.footerDistance - footer.height;
    for (const f of footer.fragments) {
      f.y += footerTop;
      if (f.kind === 'line') f.baseline += footerTop;
    }
    let top = setup.margins.top;
    if (header.height > 0) top = Math.max(top, setup.headerDistance + header.height);
    let bottom = setup.height - setup.margins.bottom;
    if (footer.height > 0) bottom = Math.min(bottom, footerTop);
    if (bottom < top + 1) bottom = top + 1;
    return {
      header: header.fragments,
      footer: footer.fragments,
      body: { x: left, y: top, width: setup.contentWidth, height: bottom - top },
    };
  }

  private newPage(section: number, tok: TokenBase, suppress: boolean): void {
    const geom = this.geoms[section]!;
    const sec = this.sections[section]!;
    const prev = this.pages.at(-1);
    const first = !prev || prev.section !== section;
    const number =
      first && sec.pageNumberStart !== undefined ? sec.pageNumberStart : prev ? prev.number + 1 : 1;
    const decor = this.decorate(section, number, first, this.numPagesGuess);
    const start: BreakToken = { ...tok, suppressSpaceBefore: suppress };
    if (this.sync && this.tentative === 0) {
      const q = this.sync.keys.get(tokenKey(start, start.block, section, number));
      const old = q === undefined ? undefined : this.sync.old[q];
      if (q !== undefined && old && rectEq(old.body, decor.body)) throw new SyncSignal(q);
    }
    const page: Page = {
      index: this.pages.length,
      number,
      section,
      width: geom.setup.width,
      height: geom.setup.height,
      body: decor.body,
      header: decor.header,
      footer: decor.footer,
      fragments: [],
      start,
    };
    this.pages.push(page);
    this.s = {
      section,
      geom,
      page,
      column: 0,
      y: decor.body.y,
      regionTop: decor.body.y,
      bottom: decor.body.y + decor.body.height,
      maxY: decor.body.y,
      colEmpty: true,
      pageEmpty: true,
      suppress,
      colSerial: (this.s?.colSerial ?? 0) + 1,
      notes: 0,
    };
  }

  private columnBreak(tok: TokenBase, hard = false): void {
    const s = this.s;
    if (s.column + 1 < s.geom.colCount) {
      s.column++;
      s.y = s.regionTop;
      s.colEmpty = true;
      s.suppress = !hard;
      s.colSerial++;
    } else {
      this.newPage(s.section, tok, !hard);
    }
  }

  private sectionBreak(section: number, b: number): void {
    const sec = this.sections[section]!;
    const geom = this.geoms[section]!;
    const kind = sec.start ?? 'nextPage';
    const s = this.s;
    const tok = token(b);
    const samePaper =
      Math.abs(geom.setup.width - s.page.width) < EPSILON &&
      Math.abs(geom.setup.height - s.page.height) < EPSILON;
    if (kind === 'continuous' && samePaper) {
      s.section = section;
      s.geom = geom;
      s.column = 0;
      s.regionTop = s.maxY;
      s.y = s.regionTop;
      s.colEmpty = true;
      s.suppress = false;
      s.colSerial++;
      if (s.bottom - s.y <= EPSILON) this.newPage(section, tok, false);
      return;
    }
    this.newPage(section, tok, false);
    const odd = this.s.page.number % 2 !== 0;
    if ((kind === 'oddPage' && !odd) || (kind === 'evenPage' && odd)) {
      this.newPage(section, tok, false);
    }
  }

  private colX(): number {
    const s = this.s;
    return s.geom.left + s.column * (s.geom.colWidth + s.geom.gap);
  }

  private advance(height: number): void {
    const s = this.s;
    s.y += height;
    if (s.y > s.maxY) s.maxY = s.y;
  }

  private snapshot(): Snapshot {
    return {
      pagesLen: this.pages.length,
      fragLen: this.s.page.fragments.length,
      state: { ...this.s },
    };
  }

  private restore(snap: Snapshot): void {
    this.pages.length = snap.pagesLen;
    snap.state.page.fragments.length = snap.fragLen;
    this.s = { ...snap.state };
  }

  // ---- blocks --------------------------------------------------------------

  private placeBlock(b: number, resume: Resume | null, allowChain: boolean): void {
    const block = this.flow[b]!.block;
    switch (block.type) {
      case 'pageBreak':
        this.newPage(this.s.section, token(b + 1), false);
        return;
      case 'columnBreak':
        this.columnBreak(token(b + 1), true);
        return;
      case 'table':
        this.placeTable(b, block, resume);
        return;
      case 'paragraph':
        if (allowChain && !resume && block.style?.keepWithNext && !this.s.colEmpty) {
          this.placeChain(b);
        } else {
          this.placeParagraph(b, block, resume?.line ?? 0);
        }
    }
  }

  /**
   * Keep-with-next: tentatively place the chain b..k (k = first block that is
   * not keep-with-next) and check that every link stays in one column. If one
   * breaks, move `b` to the next column. Only `b` is committed; later chain
   * members run their own check, which keeps pagination a pure function of
   * the state at each block (needed for incremental relayout).
   */
  private placeChain(b: number): void {
    const para = this.flow[b]!.block as Paragraph;
    const section = this.flow[b]!.section;
    let k = b + 1;
    while (
      k < this.flow.length &&
      this.flow[k]!.section === section &&
      isKeepWithNext(this.flow[k]!.block)
    ) {
      k++;
    }
    const end = this.flow[k];
    if (
      !end ||
      end.section !== section ||
      end.block.type === 'pageBreak' ||
      end.block.type === 'columnBreak'
    ) {
      this.placeParagraph(b, para, 0);
      return;
    }
    const before = this.snapshot();
    let ok: boolean;
    this.tentative++;
    try {
      this.placeParagraph(b, para, 0);
      const afterB = this.snapshot();
      for (let m = b + 1; m <= k; m++) this.placeBlock(m, null, false);
      ok = true;
      for (let m = b; m < k; m++) {
        if (this.locLast[m] !== this.locFirst[m + 1]) ok = false;
      }
      this.restore(ok ? afterB : before);
    } finally {
      this.tentative--;
    }
    if (!ok) {
      this.columnBreak(token(b));
      this.placeParagraph(b, para, 0);
    }
  }

  private placeParagraph(b: number, para: Paragraph, fromLine: number): void {
    const pl = this.engine.paragraphLayout(para, this.s.geom.colWidth, this.env, this.envKey);
    const { style, lines } = pl;
    const n = lines.length;
    let i = fromLine;
    if (i === 0 && style.pageBreakBefore && !this.s.pageEmpty) {
      this.newPage(this.s.section, token(b), false);
    }
    while (i < n) {
      const s = this.s;
      const sb = i === 0 && !(s.colEmpty && s.suppress) ? style.spaceBefore : 0;
      const avail = s.bottom - s.y - sb;
      let fit = 0;
      let h = 0;
      let notes = 0;
      while (i + fit < n) {
        const lh = lines[i + fit]!.height;
        const nh = this.notesHeight(para, lines[i + fit]!, s.notes + notes === 0);
        if (h + lh + notes + nh > avail + EPSILON) break;
        h += lh;
        notes += nh;
        fit++;
      }
      if (i + fit === n) {
        this.emitParagraphLines(b, pl, i, n, sb, para);
        break;
      }
      if (i === 0 && style.keepLinesTogether && !s.colEmpty) {
        this.columnBreak(token(b));
        continue;
      }
      let k = fit;
      if (style.widowControl && n > 1) {
        if (n - i - k === 1) k--; // widow: never carry a single last line over
        if (i === 0 && k === 1) k = 0; // orphan: never leave a single first line behind
      }
      if (k <= 0) {
        if (!s.colEmpty) {
          this.columnBreak(token(b, i, lines[i]!.start));
          continue;
        }
        k = Math.max(1, fit);
      }
      this.emitParagraphLines(b, pl, i, i + k, sb, para);
      i += k;
      this.columnBreak(token(b, i, lines[i]!.start));
    }
    this.advance(style.spaceAfter);
  }

  private emitParagraphLines(
    b: number,
    pl: ParagraphLayout,
    from: number,
    to: number,
    sb: number,
    para: Paragraph,
  ): void {
    const s = this.s;
    this.advance(sb);
    const x0 = this.colX();
    const fieldText = this.bodyFieldText();
    for (let l = from; l < to; l++) {
      const line = pl.lines[l]!;
      pushLine(s.page.fragments, 'body', line, x0, s.y, b, undefined, l, fieldText);
      this.advance(line.height);
      const nh = this.notesHeight(para, line, s.notes === 0);
      s.notes += nh;
      s.bottom -= nh;
    }
    if (from === 0) this.locFirst[b] = s.colSerial;
    if (to === pl.lines.length) this.locLast[b] = s.colSerial;
    s.colEmpty = false;
    s.pageEmpty = false;
  }

  /**
   * Height of the footnotes referenced on a line, plus the separator when they are the page's
   * first. shortcut: a footnote is never split across pages and notes in table cells reserve
   * no space; continue long notes on the next page when documents need it.
   */
  private notesHeight(para: Paragraph, line: LineLayout, first: boolean): number {
    let h = 0;
    for (const note of para.footnotes ?? []) {
      if (note.offset < line.start || note.offset >= line.end) continue;
      for (const p of note.content) {
        const pl = this.engine.paragraphLayout(p, this.s.geom.colWidth, this.env, this.envKey);
        h += pl.style.spaceBefore + pl.style.spaceAfter;
        for (const l of pl.lines) h += l.height;
      }
    }
    return h > 0 && first ? h + FOOTNOTE_SEPARATOR : h;
  }

  private bodyFieldText(): FieldText {
    const number = this.s.page.number;
    return (f) => (f === 'page' ? String(number) : '');
  }

  // ---- tables --------------------------------------------------------------

  private tableLayout(
    table: Table,
    paraLayout: (p: Paragraph, width: number) => ParagraphLayout,
  ): TableLayout {
    const margins: Margins = { ...DEFAULT_CELL_MARGINS, ...table.cellMargins };
    const rows: RowLayout[] = table.rows.map((row) => {
      let col = 0;
      let x = table.indent ?? 0;
      let content = 0;
      const cells = row.cells.map((cell) => {
        const span = Math.max(1, cell.colSpan ?? 1);
        let width = 0;
        for (let c = col; c < col + span; c++) width += table.columns[c] ?? 0;
        const inner = Math.max(1, width - margins.left - margins.right);
        const lines: CellLine[] = [];
        let y = 0;
        cell.blocks.forEach((para, pi) => {
          const pl = paraLayout(para, inner);
          y += pl.style.spaceBefore;
          pl.lines.forEach((line, lineIndex) => {
            lines.push({ line, para: pi, lineIndex, y });
            y += line.height;
          });
          y += pl.style.spaceAfter;
        });
        const layout: CellLayout = { x, width, lines, contentHeight: y };
        x += width;
        col += span;
        content = Math.max(content, y);
        return layout;
      });
      const exact = row.heightRule === 'exact' && row.height !== undefined;
      const natural = content + margins.top + margins.bottom;
      return { cells, exact, height: exact ? row.height! : Math.max(natural, row.height ?? 0) };
    });
    let headerCount = 0;
    while (headerCount < table.rows.length && table.rows[headerCount]!.header) headerCount++;
    if (headerCount === table.rows.length) headerCount = 0;
    let headerHeight = 0;
    for (let r = 0; r < headerCount; r++) headerHeight += rows[r]!.height;
    return { rows, margins, headerCount, headerHeight };
  }

  private bodyTable(table: Table): TableLayout {
    return this.engine.cachedTable(table, this.envKey, () =>
      this.tableLayout(table, (p, w) => this.engine.paragraphLayout(p, w, this.env, this.envKey)),
    );
  }

  private rowPiece(
    tl: TableLayout,
    r: number,
    from: number[] | undefined,
    limit: number | undefined,
    force: boolean,
  ): RowPiece {
    const row = tl.rows[r]!;
    const starts: number[] = [];
    const ends: number[] = [];
    const shifts: number[] = [];
    let content = 0;
    let complete = true;
    let progressed = false;
    row.cells.forEach((cl, c) => {
      const st = from?.[c] ?? 0;
      const len = cl.lines.length;
      const shift = st === 0 ? 0 : st < len ? cl.lines[st]!.y : cl.contentHeight;
      let end = len;
      if (limit !== undefined) {
        end = st;
        while (end < len) {
          const ln = cl.lines[end]!;
          if (ln.y - shift + ln.line.height > limit + EPSILON) break;
          end++;
        }
        if (force && end === st && st < len) end = st + 1;
      }
      let h: number;
      if (end === len) h = cl.contentHeight - shift;
      else if (end === st) h = 0;
      else {
        const ln = cl.lines[end - 1]!;
        h = ln.y + ln.line.height - shift;
      }
      content = Math.max(content, h);
      if (end < len) complete = false;
      if (end > st) progressed = true;
      starts.push(st);
      ends.push(end);
      shifts.push(shift);
    });
    const natural = content + tl.margins.top + tl.margins.bottom;
    const height = row.exact ? row.height : complete && !from ? row.height : natural;
    return { starts, ends, shifts, height, complete, progressed };
  }

  private emitRow(
    target: Fragment[],
    area: Fragment['area'],
    tl: TableLayout,
    r: number,
    piece: RowPiece,
    x0: number,
    y: number,
    block: number,
    fieldText: FieldText | undefined,
  ): void {
    const row = tl.rows[r]!;
    const m = tl.margins;
    row.cells.forEach((cl, c) => {
      target.push({
        kind: 'cell',
        area,
        x: x0 + cl.x,
        y,
        width: cl.width,
        height: piece.height,
        block,
        row: r,
        col: c,
      });
      const shift = piece.shifts[c]!;
      for (let k = piece.starts[c]!; k < piece.ends[c]!; k++) {
        const ln = cl.lines[k]!;
        const ref: CellRef = { row: r, col: c, para: ln.para };
        pushLine(
          target,
          area,
          ln.line,
          x0 + cl.x + m.left,
          y + m.top + ln.y - shift,
          block,
          ref,
          ln.lineIndex,
          fieldText,
        );
      }
    });
  }

  private placeTable(b: number, table: Table, resume: Resume | null): void {
    const tl = this.bodyTable(table);
    let r = resume?.row ?? 0;
    let from = resume?.cellLines;
    let topY = this.s.colEmpty ? this.s.y : -Infinity;
    let first = true;
    const emit = (row: number, piece: RowPiece): void => {
      const s = this.s;
      this.emitRow(
        s.page.fragments,
        'body',
        tl,
        row,
        piece,
        this.colX(),
        s.y,
        b,
        this.bodyFieldText(),
      );
      this.advance(piece.height);
      if (first && !resume) this.locFirst[b] = s.colSerial;
      first = false;
      this.locLast[b] = s.colSerial;
      s.colEmpty = false;
      s.pageEmpty = false;
    };
    const placeHeaders = (): void => {
      if (tl.headerCount > 0 && r >= tl.headerCount) {
        for (let h = 0; h < tl.headerCount; h++)
          emit(h, this.rowPiece(tl, h, undefined, undefined, false));
      }
      topY = this.s.y;
    };
    const breakColumn = (): void => {
      this.columnBreak(token(b, 0, 0, r, from));
      placeHeaders();
    };
    if (resume) placeHeaders();
    while (r < tl.rows.length) {
      const s = this.s;
      const row = tl.rows[r]!;
      const fullPiece = this.rowPiece(tl, r, from, undefined, false);
      const avail = s.bottom - s.y;
      const atTop = s.colEmpty || s.y <= topY + EPSILON;
      if (fullPiece.height <= avail + EPSILON) {
        emit(r++, fullPiece);
        from = undefined;
        continue;
      }
      const repeat = tl.headerCount > 0 && r >= tl.headerCount ? tl.headerHeight : 0;
      const colAvail = s.bottom - s.regionTop - repeat;
      if (!atTop && (row.exact || fullPiece.height <= colAvail + EPSILON)) {
        breakColumn();
        continue;
      }
      if (row.exact) {
        emit(r++, fullPiece);
        from = undefined;
        continue;
      }
      const limit = avail - tl.margins.top - tl.margins.bottom;
      const piece = this.rowPiece(tl, r, from, limit, atTop);
      if (!piece.progressed && !piece.complete) {
        breakColumn();
        continue;
      }
      emit(r, piece);
      if (piece.complete) {
        r++;
        from = undefined;
      } else {
        from = piece.ends;
        breakColumn();
      }
    }
  }

  // ---- headers / footers ---------------------------------------------------

  private layoutStatic(
    blocks: Block[],
    area: 'header' | 'footer',
    x: number,
    y0: number,
    width: number,
    fieldText: FieldText,
  ): { fragments: Fragment[]; height: number } {
    const fragments: Fragment[] = [];
    if (!blocks.length) return { fragments, height: 0 };
    const env: ParagraphEnv = { ...this.env, fieldValue: fieldText };
    const paraLayout = (p: Paragraph, w: number): ParagraphLayout => layoutParagraph(p, w, env);
    let y = y0;
    blocks.forEach((block, i) => {
      if (block.type === 'paragraph') {
        const pl = paraLayout(block, width);
        y += pl.style.spaceBefore;
        pl.lines.forEach((line, l) => {
          pushLine(fragments, area, line, x, y, i, undefined, l, undefined);
          y += line.height;
        });
        y += resolveParagraphStyle(block.style).spaceAfter;
      } else if (block.type === 'table') {
        const tl = this.tableLayout(block, paraLayout);
        tl.rows.forEach((_, r) => {
          const piece = this.rowPiece(tl, r, undefined, undefined, false);
          this.emitRow(fragments, area, tl, r, piece, x, y, i, undefined);
          y += piece.height;
        });
      }
    });
    return { fragments, height: y - y0 };
  }
}

function pushLine(
  target: Fragment[],
  area: Fragment['area'],
  line: LineLayout,
  x0: number,
  y: number,
  block: number,
  cell: CellRef | undefined,
  lineIndex: number,
  fieldText: FieldText | undefined,
): void {
  const baseline = y + line.baseline;
  const runs: GlyphRun[] = line.runs.map((run) => {
    const out: GlyphRun = { ...run, x: run.x + x0 };
    if (run.field && fieldText) {
      const value = fieldText(run.field);
      if (value) out.text = value;
    }
    return out;
  });
  const frag: LineFragment = {
    kind: 'line',
    area,
    x: line.x + x0,
    y,
    width: line.width,
    height: line.height,
    baseline,
    textX: line.textX + x0,
    runs,
    block,
    line: lineIndex,
    start: line.start,
    end: line.end,
    last: line.last,
  };
  if (cell) frag.cell = cell;
  target.push(frag);
  for (const run of runs) {
    if (run.kind !== 'image') continue;
    const height = run.height ?? 0;
    target.push({
      kind: 'image',
      area,
      x: run.x,
      y: baseline - height,
      width: run.width,
      height,
      block,
      ...(cell ? { cell } : {}),
      offset: run.start,
      ...(run.imageId === undefined ? {} : { imageId: run.imageId }),
    });
  }
}
