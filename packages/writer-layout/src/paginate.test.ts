import { describe, expect, it } from 'vitest';
import {
  cell,
  columnBreak,
  field,
  image,
  pageBreak,
  paragraph,
  row,
  table,
  text,
} from './builders';
import type { CellFragment, ImageFragment, LineFragment, Page } from './layout';
import type { Paragraph, ParagraphStyle } from './model';
import {
  bodyLines,
  doc,
  filler,
  lineText,
  multiDoc,
  pageTexts,
  run,
  section,
  SMALL_PAGE,
} from './test-utils';

const p = (lines: number, style?: Partial<ParagraphStyle>, tag = 'x'): Paragraph =>
  paragraph(filler(lines, tag), style);
const lineCounts = (pages: Page[]): number[] => pages.map((pg) => bodyLines(pg).length);
const firstY = (page: Page | undefined): number | undefined => bodyLines(page)[0]?.y;
const cells = (page: Page | undefined): CellFragment[] =>
  (page?.fragments ?? []).filter((f): f is CellFragment => f.kind === 'cell');

describe('page filling', () => {
  it('fills pages line by line and positions lines from the top margin', () => {
    const layout = run(doc([p(10), p(10), p(10)]));
    expect(lineCounts(layout.pages)).toEqual([18, 12]);
    const lines = bodyLines(layout.pages[0]);
    expect(lines[0]).toMatchObject({ x: 10, y: 10, width: 180, height: 10, baseline: 18 });
    expect(lines[17]!.y).toBe(180);
    expect(layout.pages[1]!.start).toMatchObject({ block: 1, line: 8, offset: 240, row: 0 });
  });

  it('always produces at least one page', () => {
    expect(run(doc([])).pages).toHaveLength(1);
    expect(run({ sections: [] }).pages).toHaveLength(1);
  });

  it('handles landscape orientation and default letter size', () => {
    const layout = run({ sections: [{ page: { orientation: 'landscape' }, blocks: [p(1)] }] });
    expect(layout.pages[0]).toMatchObject({ width: 792, height: 612 });
    expect(layout.pages[0]!.body).toEqual({ x: 72, y: 72, width: 648, height: 468 });
  });
});

describe('paragraph spacing', () => {
  it('adds space after and the next space before (no collapsing)', () => {
    const layout = run(doc([p(1, { spaceAfter: 6 }), p(1, { spaceBefore: 4 })]));
    expect(bodyLines(layout.pages[0]).map((l) => l.y)).toEqual([10, 30]);
  });

  it('applies space before on the first page of the document', () => {
    expect(firstY(run(doc([p(1, { spaceBefore: 20 })])).pages[0])).toBe(30);
  });

  it('suppresses space before at the top of a page after a natural break', () => {
    const layout = run(doc([p(18), p(1, { spaceBefore: 20 })]));
    expect(layout.pages).toHaveLength(2);
    expect(firstY(layout.pages[1])).toBe(10);
    expect(layout.pages[1]!.start.suppressSpaceBefore).toBe(true);
  });

  it('keeps space before after a hard page break', () => {
    const layout = run(doc([p(1), pageBreak(), p(1, { spaceBefore: 20 })]));
    expect(firstY(layout.pages[1])).toBe(30);
  });

  it('lets space after overflow the page bottom without pushing the paragraph', () => {
    const layout = run(doc([p(17, { spaceAfter: 50 }), p(1)]));
    expect(lineCounts(layout.pages)).toEqual([17, 1]);
    const tight = run(doc([p(16), p(1, { spaceAfter: 50 })]));
    expect(lineCounts(tight.pages)).toEqual([17]);
  });
});

describe('widow and orphan control', () => {
  it('moves a paragraph whose only first line would be orphaned', () => {
    const layout = run(doc([p(17), p(3, {}, 'y')]));
    expect(lineCounts(layout.pages)).toEqual([17, 3]);
    const off = run(doc([p(17), p(3, { widowControl: false }, 'y')]));
    expect(lineCounts(off.pages)).toEqual([18, 2]);
  });

  it('pulls a line forward so a single last line is never widowed', () => {
    const layout = run(doc([p(15), p(4, {}, 'y')]));
    expect(lineCounts(layout.pages)).toEqual([17, 2]);
    const off = run(doc([p(15), p(4, { widowControl: false }, 'y')]));
    expect(lineCounts(off.pages)).toEqual([18, 1]);
  });

  it('moves a three-line paragraph whole when only two lines fit', () => {
    const layout = run(doc([p(16), p(3, {}, 'y')]));
    expect(lineCounts(layout.pages)).toEqual([16, 3]);
  });

  it('breaks anyway when a paragraph is too long for any page', () => {
    const layout = run(doc([p(40)]));
    expect(lineCounts(layout.pages)).toEqual([18, 18, 4]);
  });
});

describe('keep with next and keep lines together', () => {
  it('moves a keep-with-next heading to the page of the following paragraph', () => {
    const heading = paragraph('Heading', { keepWithNext: true });
    const layout = run(doc([p(17), heading, p(3, {}, 'y')]));
    expect(pageTexts(layout)[1]![0]).toBe('Heading');
    expect(lineCounts(layout.pages)).toEqual([17, 4]);
  });

  it('moves a whole chain of keep-with-next paragraphs', () => {
    const h1 = paragraph('H1', { keepWithNext: true });
    const h2 = paragraph('H2', { keepWithNext: true });
    const layout = run(doc([p(16), h1, h2, p(3, {}, 'y')]));
    expect(pageTexts(layout)[1]!.slice(0, 2)).toEqual(['H1', 'H2']);
    expect(lineCounts(layout.pages)).toEqual([16, 5]);
  });

  it('leaves keep-with-next alone when the link already holds', () => {
    const heading = paragraph('Heading', { keepWithNext: true });
    const layout = run(doc([p(10), heading, p(3, {}, 'y')]));
    expect(lineCounts(layout.pages)).toEqual([14]);
  });

  it('ignores keep-with-next at the top of a page', () => {
    const heading = paragraph('Heading', { keepWithNext: true });
    const layout = run(doc([heading, p(30, {}, 'y')]));
    expect(lineCounts(layout.pages)).toEqual([18, 13]);
  });

  it('moves a keep-lines-together paragraph to the next page', () => {
    const layout = run(doc([p(15), p(5, { keepLinesTogether: true }, 'y')]));
    expect(lineCounts(layout.pages)).toEqual([15, 5]);
    const long = run(doc([p(15), p(20, { keepLinesTogether: true }, 'y')]));
    expect(lineCounts(long.pages)).toEqual([15, 18, 2]);
  });
});

describe('explicit breaks', () => {
  it('starts a new page for page-break-before unless the page is still empty', () => {
    const layout = run(doc([p(1, { pageBreakBefore: true }), p(1, { pageBreakBefore: true })]));
    expect(lineCounts(layout.pages)).toEqual([1, 1]);
  });

  it('starts a new page at a page break', () => {
    const layout = run(doc([p(1), pageBreak(), p(1)]));
    expect(lineCounts(layout.pages)).toEqual([1, 1]);
    expect(layout.pages[1]!.start).toMatchObject({ block: 2, suppressSpaceBefore: false });
  });

  it('flows through columns and honours column breaks', () => {
    const cols = { columns: { count: 2, gap: 20 } };
    const many = Array.from({ length: 40 }, () => paragraph('a'));
    const layout = run(doc(many, cols));
    expect(lineCounts(layout.pages)).toEqual([36, 4]);
    const lines = bodyLines(layout.pages[0]);
    expect(lines[17]).toMatchObject({ x: 10, y: 180, width: 80 });
    expect(lines[18]).toMatchObject({ x: 110, y: 10 });

    const broken = run(doc([paragraph('a'), columnBreak(), paragraph('b')], cols));
    expect(bodyLines(broken.pages[0]).map((l) => [l.x, l.y])).toEqual([
      [10, 10],
      [110, 10],
    ]);
    const twice = run(doc([paragraph('a'), columnBreak(), columnBreak(), paragraph('b')], cols));
    expect(lineCounts(twice.pages)).toEqual([1, 1]);
  });
});

describe('sections', () => {
  it('starts a next-page section with its own page setup', () => {
    const layout = run(
      multiDoc([section([p(1)]), section([p(1)], { page: { ...SMALL_PAGE, width: 300 } })]),
    );
    expect(layout.pages.map((pg) => [pg.section, pg.width])).toEqual([
      [0, 200],
      [1, 300],
    ]);
    expect(bodyLines(layout.pages[1])[0]!.width).toBe(280);
  });

  it('continues a continuous section on the same page with new columns', () => {
    const layout = run(
      multiDoc([
        section([p(2)]),
        section([paragraph('a'), columnBreak(), paragraph('b')], {
          start: 'continuous',
          columns: { count: 2, gap: 20 },
        }),
      ]),
    );
    expect(layout.pages).toHaveLength(1);
    expect(bodyLines(layout.pages[0]).map((l) => [l.x, l.y])).toEqual([
      [10, 10],
      [10, 20],
      [10, 30],
      [110, 30],
    ]);
  });

  it('inserts a blank page for odd-page sections and restarts numbering', () => {
    const layout = run(multiDoc([section([p(1)]), section([p(1)], { start: 'oddPage' })]));
    expect(lineCounts(layout.pages)).toEqual([1, 0, 1]);
    expect(layout.pages.map((pg) => pg.number)).toEqual([1, 2, 3]);
    const restarted = run(multiDoc([section([p(1)]), section([p(1)], { pageNumberStart: 1 })]));
    expect(restarted.pages.map((pg) => pg.number)).toEqual([1, 1]);
  });
});

describe('headers and footers', () => {
  const footer = [paragraph([text('Page '), field('page'), text(' of '), field('numPages')])];

  it('lets tall headers and footers push the body margins', () => {
    const header = [paragraph('h1\nh2\nh3')];
    const layout = run(doc([p(30)], { header, footer: [paragraph('f1\nf2')] }));
    const page = layout.pages[0]!;
    // Header: 5 + 30 = 35 > top margin 10. Footer top: 200 - 5 - 20 = 175.
    expect(page.body).toEqual({ x: 10, y: 35, width: 180, height: 140 });
    expect(lineCounts(layout.pages)).toEqual([14, 14, 2]);
    expect((page.header[0] as LineFragment).y).toBe(5);
    expect((page.footer[0] as LineFragment).y).toBe(175);
  });

  it('resolves page number fields on every page', () => {
    const layout = run(doc([p(40)], { footer }));
    const texts = layout.pages.map((pg) => pg.footer.map((f) => lineText(f as LineFragment)));
    expect(texts).toEqual([['Page 1 of 3'], ['Page 2 of 3'], ['Page 3 of 3']]);
  });

  it('uses the first-page header on the first page of a section', () => {
    const layout = run(
      doc([p(30)], { header: [paragraph('Running')], firstPageHeader: [paragraph('Title')] }),
    );
    const headers = layout.pages.map((pg) => lineText(pg.header[0] as LineFragment));
    expect(headers).toEqual(['Title', 'Running']);
  });

  it('renders page fields in body text', () => {
    const layout = run(doc([p(18), paragraph([text('on '), field('page')])]));
    expect(lineText(bodyLines(layout.pages[1])[0]!)).toBe('on 2');
  });
});

describe('tables', () => {
  const rows = (n: number) => Array.from({ length: n }, (_, i) => row([`r${i}`, `v${i}`]));

  it('lays out cells with fixed widths and paragraphs inside', () => {
    const layout = run(doc([table([90, 90], [row(['a', 'b'])])]));
    const cs = cells(layout.pages[0]);
    expect(cs.map((c) => [c.x, c.y, c.width, c.height, c.row, c.col])).toEqual([
      [10, 10, 90, 10, 0, 0],
      [100, 10, 90, 10, 0, 1],
    ]);
    const lines = bodyLines(layout.pages[0]);
    expect(lines.map((l) => [l.x, l.cell])).toEqual([
      [15.4, { row: 0, col: 0, para: 0 }],
      [105.4, { row: 0, col: 1, para: 0 }],
    ]);
  });

  it('repeats header rows on every page the table continues on', () => {
    const t = table([90, 90], [row(['H1', 'H2'], { header: true }), ...rows(30)]);
    const layout = run(doc([t]));
    expect(layout.pages).toHaveLength(2);
    const second = cells(layout.pages[1]);
    expect(second[0]).toMatchObject({ row: 0, y: 10 });
    expect(second[2]).toMatchObject({ row: 18, y: 20 });
    expect(layout.pages[1]!.start).toMatchObject({ block: 0, row: 18 });
    expect(cells(layout.pages[0])).toHaveLength(36);
  });

  it('moves a row that does not fit to the next page whole', () => {
    const t = table([180], [row([cell(['a', 'b', 'c', 'd', 'e'].map((s) => paragraph(s)))])]);
    const layout = run(doc([p(15), t]));
    expect(cells(layout.pages[1])).toHaveLength(1);
    expect(cells(layout.pages[1])[0]).toMatchObject({ y: 10, height: 50 });
  });

  it('splits a row taller than a page at line boundaries', () => {
    const long = paragraph(Array.from({ length: 30 }, () => 'aaaaaaaaaaaa').join(' '));
    const t = table([90, 90], [row([cell([long]), 'short'])]);
    const layout = run(doc([t]));
    expect(layout.pages).toHaveLength(2);
    expect(cells(layout.pages[0]).map((c) => c.height)).toEqual([180, 180]);
    expect(cells(layout.pages[1]).map((c) => c.height)).toEqual([120, 120]);
    expect(lineCounts(layout.pages)).toEqual([19, 12]);
    expect(layout.pages[1]!.start.cellLines).toEqual([18, 1]);
  });

  it('applies exact and at-least row heights', () => {
    const t = table(
      [90],
      [
        row(['a'], { height: 30, heightRule: 'atLeast' }),
        row(['b'], { height: 4, heightRule: 'exact' }),
      ],
    );
    const cs = cells(run(doc([t])).pages[0]);
    expect(cs.map((c) => c.height)).toEqual([30, 4]);
  });
});

describe('inline images', () => {
  it('emits image rectangles sitting on the baseline', () => {
    const layout = run(doc([paragraph([text('ab'), image(50, 40, 'pic')])]));
    const img = layout.pages[0]!.fragments.find((f): f is ImageFragment => f.kind === 'image');
    expect(img).toMatchObject({
      x: 22,
      y: 10,
      width: 50,
      height: 40,
      block: 0,
      offset: 2,
      imageId: 'pic',
    });
  });
});
