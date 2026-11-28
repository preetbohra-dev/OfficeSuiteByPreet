import { describe, expect, it } from 'vitest';
import { paragraph, row, table, text } from './builders';
import { LayoutEngine } from './engine';
import { MonospaceMeasurer } from './measure';
import type { Block, LayoutDocument } from './model';
import { rng } from './test-utils';

const WORDS =
  'the quick brown fox jumps over a lazy dog while typesetting engines paginate text'.split(' ');

/** Letter pages, 11pt text: up to 58 lines of 98 characters per page. */
function bigDoc(pages: number, seed = 7): LayoutDocument {
  const rand = rng(seed);
  const blocks: Block[] = [];
  const say = (n: number) =>
    Array.from({ length: n }, () => WORDS[Math.floor(rand() * WORDS.length)]).join(' ');
  // Calibrated so `pages` is roughly the resulting page count.
  const count = Math.ceil(pages * 6.5);
  for (let i = 0; i < count; i++) {
    const r = rand();
    if (r < 0.1)
      blocks.push(
        paragraph(
          say(4),
          { keepWithNext: true, spaceBefore: 12, spaceAfter: 6 },
          { size: 16, bold: true },
        ),
      );
    else if (r < 0.13)
      blocks.push(
        table(
          [150, 150, 168],
          [
            row(['A', 'B', 'C'], { header: true }),
            row([say(10), say(6), say(3)]),
            row(['1', '2', '3']),
          ],
        ),
      );
    else
      blocks.push(
        paragraph(
          [
            text(say(30 + Math.floor(rand() * 120))),
            text(' emphasis ', { italic: true }),
            text(say(20)),
          ],
          {
            align: rand() < 0.4 ? 'justify' : 'left',
            spaceAfter: 8,
            firstLine: 18,
          },
        ),
      );
  }
  return {
    defaultFont: { family: 'Mono', size: 11 },
    sections: [{ blocks, footer: [paragraph('Footer text')] }],
  };
}

function time(fn: () => void): number {
  const t0 = performance.now();
  fn();
  return performance.now() - t0;
}

describe('performance', () => {
  it('lays out 100 pages well under a second with the fake measurer', () => {
    const d = bigDoc(100);
    const engine = new LayoutEngine({ measurer: new MonospaceMeasurer() });
    let pages = 0;
    const ms = time(() => {
      pages = engine.layout(d).pages.length;
    });
    expect(pages).toBeGreaterThanOrEqual(100);
    expect(ms).toBeLessThan(1000);
  });

  it('benchmark: ~300 pages full layout and incremental relayout', () => {
    const d = bigDoc(300);
    const engine = new LayoutEngine({ measurer: new MonospaceMeasurer() });
    let layout = engine.layout(d);
    const cold = time(() => {
      layout = new LayoutEngine({ measurer: new MonospaceMeasurer() }).layout(d);
    });
    const warm = time(() => {
      layout = engine.layout(d);
    });
    // Edit a paragraph in the middle of the document.
    const blocks = [...d.sections[0]!.blocks];
    const mid = Math.floor(blocks.length / 2);
    blocks[mid] = paragraph('A short replacement paragraph.');
    const edited: LayoutDocument = { ...d, sections: [{ ...d.sections[0]!, blocks }] };
    let relaid = 0;
    const incremental = time(() => {
      relaid = engine.relayout(edited, layout, { from: mid }).changedPages.length;
    });
    console.log(
      `writer-layout: ${layout.pages.length} pages, cold ${cold.toFixed(1)} ms, ` +
        `warm (cached lines) ${warm.toFixed(1)} ms, edit relayout ${incremental.toFixed(2)} ms ` +
        `(${relaid} pages changed)`,
    );
    expect(layout.pages.length).toBeGreaterThanOrEqual(250);
    expect(cold).toBeLessThan(5000);
  });
});
