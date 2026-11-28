import { describe, expect, it } from 'vitest';
import { image, pageBreak, paragraph, row, table, text } from './builders';
import { findLine, pointToPosition, positionToPoint } from './hittest';
import type { Position } from './hittest';
import { paragraphLength } from './lines';
import type { Block, Paragraph } from './model';
import { doc, filler, measurer, run } from './test-utils';

const blocks: Block[] = [
  paragraph('Hello world, this wraps onto a second line for sure.'),
  paragraph('Justified text spreads its spaces out across lines nicely.', { align: 'justify' }),
  paragraph('Centered', { align: 'center' }),
  paragraph('a\tb\ttab stops', { indentLeft: 12, firstLine: 6 }),
  paragraph(''),
  paragraph('two\nlines'),
  paragraph([text('mixed '), text('BIG', { size: 20, bold: true }), text(' and '), image(20, 12)]),
  paragraph('abcdefghijklmnopqrstuvwxyzabcdefghijklmnop'),
  table([90, 90], [row(['cell one text that wraps', 'two']), row(['three', ''])]),
  paragraph(filler(25)),
  pageBreak(),
  paragraph('After the break.', { spaceBefore: 6 }),
];

function positions(): Position[] {
  const out: Position[] = [];
  blocks.forEach((b, block) => {
    const add = (p: Paragraph, cell?: Position['cell']) => {
      for (let offset = 0; offset <= paragraphLength(p); offset++) {
        out.push(cell ? { block, offset, cell } : { block, offset });
      }
    };
    if (b.type === 'paragraph') add(b);
    if (b.type === 'table') {
      b.rows.forEach((r, ri) =>
        r.cells.forEach((c, ci) =>
          c.blocks.forEach((p, para) => add(p, { row: ri, col: ci, para })),
        ),
      );
    }
  });
  return out;
}

describe('hit testing', () => {
  const layout = run(doc(blocks));

  it('maps every position to a point and back to the same position', () => {
    const all = positions();
    expect(all.length).toBeGreaterThan(300);
    for (const pos of all) {
      const pt = positionToPoint(layout, pos, measurer);
      expect(pt, JSON.stringify(pos)).not.toBeNull();
      const back = pointToPosition(layout, pt!.page, pt!.x, pt!.y + pt!.height / 2, measurer);
      expect(back, JSON.stringify(pos)).toEqual(pos);
    }
  });

  it('puts a wrap-point offset at the start of the following line', () => {
    const first = findLine(layout, { block: 0, offset: 0 })!.line;
    const atWrap = positionToPoint(layout, { block: 0, offset: first.end }, measurer)!;
    expect(atWrap.y).toBe(first.y + first.height);
    expect(atWrap.x).toBe(10);
  });

  it('finds positions on later pages', () => {
    const pt = positionToPoint(layout, { block: 11, offset: 3 }, measurer)!;
    expect(pt.page).toBe(layout.pages.length - 1);
    expect(pt).toMatchObject({ x: 28, y: 16, height: 10, baseline: 24 });
  });

  it('clamps points outside text to the nearest line edge', () => {
    expect(pointToPosition(layout, 0, -50, 15, measurer)).toEqual({ block: 0, offset: 0 });
    const end = pointToPosition(layout, 0, 500, 15, measurer)!;
    expect(end.block).toBe(0);
    expect(end.offset).toBe(findLine(layout, { block: 0, offset: 0 })!.line.end);
    // Past the end of a line that ends in a manual break: before the break.
    const twoLines = findLine(layout, { block: 5, offset: 0 })!.line;
    expect(pointToPosition(layout, 0, 500, twoLines.y + 1, measurer)).toEqual({
      block: 5,
      offset: 3,
    });
    expect(pointToPosition(layout, 99, 0, 0, measurer)).toBeNull();
  });

  it('returns null for positions that are not laid out', () => {
    expect(positionToPoint(layout, { block: 99, offset: 0 }, measurer)).toBeNull();
  });
});
