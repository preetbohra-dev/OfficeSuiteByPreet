import { describe, expect, it } from 'vitest';
import { paragraph } from './builders';
import { FOOTNOTE_SEPARATOR } from './engine';
import type { Page } from './layout';
import type { Paragraph } from './model';
import { bodyLines, doc, filler, run } from './test-utils';

// SMALL_PAGE: 18 body lines of 10pt per page.
const p = (lines: number, tag = 'x'): Paragraph => paragraph(filler(lines, tag));
const withNotes = (para: Paragraph, ...notes: [offset: number, lines: number][]): Paragraph => ({
  ...para,
  footnotes: notes.map(([offset, lines]) => ({ offset, content: [p(lines, 'n')] })),
});
const lineCounts = (pages: Page[]) => pages.map((pg) => bodyLines(pg).length);

describe('footnotes', () => {
  it('takes the note and separator from the bottom of the reference page', () => {
    expect(FOOTNOTE_SEPARATOR).toBe(12);
    // 10 lines, then 8 left: a 2-line note plus separator costs 32pt, so only 4 more fit.
    const layout = run(doc([p(10), withNotes(p(10), [0, 2])]));
    expect(lineCounts(layout.pages)).toEqual([14, 6]);
  });

  it('moves the reference line to the next page when its note does not fit', () => {
    // 17 lines leave one; that line's note needs 32pt more than the 10pt left.
    const layout = run(doc([p(17), withNotes(p(3), [0, 2])]));
    expect(lineCounts(layout.pages)).toEqual([17, 3]);
  });

  it('draws one separator per page however many notes it holds', () => {
    // Two 1-line notes on the first line: 10 + 10 + 12.
    const layout = run(doc([withNotes(p(18), [0, 1], [1, 1])]));
    expect(lineCounts(layout.pages)[0]).toBe(18 - 4);
  });

  it('ignores notes whose offset is outside the paragraph', () => {
    const layout = run(doc([withNotes(p(18), [9999, 5])]));
    expect(lineCounts(layout.pages)).toEqual([18]);
  });

  it('still places a line whose note is taller than the page', () => {
    const layout = run(doc([withNotes(p(3), [0, 40]), p(2)]));
    expect(layout.pages.length).toBeGreaterThan(1);
    expect(lineCounts(layout.pages).reduce((a, b) => a + b, 0)).toBe(5);
  });
});
