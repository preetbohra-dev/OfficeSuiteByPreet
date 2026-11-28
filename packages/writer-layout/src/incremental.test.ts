import { describe, expect, it } from 'vitest';
import { columnBreak, field, pageBreak, paragraph, row, table, text } from './builders';
import { LayoutEngine } from './engine';
import type { Block, LayoutDocument, Paragraph, Section } from './model';
import { filler, measurer, multiDoc, rng, section } from './test-utils';

const WORDS = ['lorem', 'ipsum', 'dolor', 'sit', 'amet', 'consectetur', 'adipiscing', 'elit', 'a'];

function words(rand: () => number, n: number): string {
  return Array.from({ length: n }, () => WORDS[Math.floor(rand() * WORDS.length)]).join(' ');
}

function randomBlock(rand: () => number): Block {
  const r = rand();
  if (r < 0.1) return paragraph(words(rand, 2), { keepWithNext: true, spaceBefore: 6 });
  if (r < 0.14)
    return table(
      [60, 60, 60],
      [
        row(['H', 'H', 'H'], { header: true }),
        row(['a', words(rand, 8), 'c']),
        row(['d', 'e', 'f']),
      ],
    );
  if (r < 0.17) return pageBreak();
  if (r < 0.2) return paragraph(words(rand, 30), { keepLinesTogether: true });
  return paragraph(words(rand, 5 + Math.floor(rand() * 60)), {
    spaceAfter: rand() < 0.5 ? 4 : 0,
    align: rand() < 0.3 ? 'justify' : 'left',
    widowControl: rand() < 0.9,
  });
}

function randomDoc(seed: number, count: number): LayoutDocument {
  const rand = rng(seed);
  const blocks = Array.from({ length: count }, () => randomBlock(rand));
  const footer = [paragraph([text('Page '), field('page'), text(' of '), field('numPages')])];
  return multiDoc([
    section(blocks.slice(0, count / 2), { footer }),
    section(blocks.slice(count / 2), { footer, columns: { count: 2, gap: 12 } }),
  ]);
}

/** Replaces, inserts or removes blocks at a global index, returning a new document. */
function edit(d: LayoutDocument, at: number, remove: number, insert: Block[]): LayoutDocument {
  let offset = 0;
  const sections: Section[] = d.sections.map((s) => {
    const start = offset;
    offset += s.blocks.length;
    const local = at - start;
    if (
      local < 0 ||
      local > s.blocks.length ||
      (local === s.blocks.length && offset < countAll(d))
    ) {
      return s;
    }
    const blocks = [...s.blocks];
    blocks.splice(local, remove, ...insert);
    return { ...s, blocks };
  });
  return { ...d, sections };
}

const countAll = (d: LayoutDocument): number => d.sections.reduce((n, s) => n + s.blocks.length, 0);

function blockAt(d: LayoutDocument, at: number): Block {
  return d.sections.flatMap((s) => s.blocks)[at]!;
}

describe('incremental relayout', () => {
  it('equals a full relayout for random edits', () => {
    const rand = rng(42);
    for (let seed = 1; seed <= 20; seed++) {
      const engine = new LayoutEngine({ measurer });
      let d = randomDoc(seed, 60);
      let layout = engine.layout(d);
      for (let step = 0; step < 8; step++) {
        const total = countAll(d);
        const at = Math.floor(rand() * total);
        const kind = rand();
        let next: LayoutDocument;
        let change;
        if (kind < 0.5) {
          const old = blockAt(d, at);
          const replacement =
            old.type === 'paragraph'
              ? { ...old, content: [text(words(rand, 1 + Math.floor(rand() * 80)))] }
              : randomBlock(rand);
          next = edit(d, at, 1, [replacement]);
          change = { from: at };
        } else if (kind < 0.8) {
          const added = [randomBlock(rand), randomBlock(rand)];
          next = edit(d, at, 0, added);
          change = { from: at, delta: 2 };
        } else {
          if (total < 4) continue;
          next = edit(d, at, 1, []);
          change = { from: at, to: at - 1, delta: -1 };
        }
        const result = engine.relayout(next, layout, change);
        const full = new LayoutEngine({ measurer }).layout(next);
        expect(result.layout, `seed ${seed} step ${step}`).toEqual(full);
        d = next;
        layout = result.layout;
      }
    }
  }, 30_000);

  it('stops early once page starts re-synchronise and reports changed pages', () => {
    const blocks: Block[] = [];
    for (let i = 0; i < 10; i++) {
      blocks.push(paragraph(filler(20, 'a')), paragraph(filler(10, 'b')), pageBreak());
    }
    const d = multiDoc([section(blocks)]);
    const engine = new LayoutEngine({ measurer });
    const before = engine.layout(d);
    expect(before.pages).toHaveLength(21);

    const changed = edit(d, 3, 1, [paragraph(filler(25, 'c'))]);
    const result = engine.relayout(changed, before, { from: 3 });
    expect(result.layout).toEqual(new LayoutEngine({ measurer }).layout(changed));
    expect(result.firstRelaidPage).toBe(1);
    expect(result.changedPages).toEqual([1, 2, 3]);
    expect(result.reusedPages).toBe(17);
    // Untouched pages are shared with the previous layout.
    expect(result.layout.pages[10]).toBe(before.pages[10]);
  });

  it('shifts block indices of reused pages after insertions', () => {
    const blocks: Block[] = [];
    for (let i = 0; i < 6; i++) blocks.push(paragraph(filler(5)), pageBreak());
    const d = multiDoc([section(blocks)]);
    const engine = new LayoutEngine({ measurer });
    const before = engine.layout(d);
    const inserted = edit(d, 0, 0, [paragraph('new')]);
    const result = engine.relayout(inserted, before, { from: 0, delta: 1 });
    expect(result.layout).toEqual(new LayoutEngine({ measurer }).layout(inserted));
    expect(result.changedPages).toEqual([0]);
    expect(result.layout.pages[3]!.start.block).toBe(7);
  });

  it('re-lays out from an earlier keep-with-next paragraph', () => {
    const heading: Paragraph = paragraph('Heading', { keepWithNext: true });
    const d = multiDoc([section([paragraph(filler(16)), heading, paragraph('short')])]);
    const engine = new LayoutEngine({ measurer });
    const before = engine.layout(d);
    expect(before.pages).toHaveLength(1);
    const grown = edit(d, 2, 1, [paragraph(filler(3, 'y'))]);
    const result = engine.relayout(grown, before, { from: 2 });
    expect(result.layout).toEqual(new LayoutEngine({ measurer }).layout(grown));
    expect(result.layout.pages).toHaveLength(2);
  });

  it('updates NUMPAGES footers on reused pages when the page count changes', () => {
    const footer = [paragraph([field('numPages')])];
    const blocks: Block[] = [paragraph(filler(5)), pageBreak(), paragraph(filler(5))];
    const d = multiDoc([section(blocks, { footer })]);
    const engine = new LayoutEngine({ measurer });
    const before = engine.layout(d);
    const longer = edit(d, 3, 0, [pageBreak(), paragraph('x')]);
    const result = engine.relayout(longer, before, { from: 3, delta: 2 });
    expect(result.layout).toEqual(new LayoutEngine({ measurer }).layout(longer));
    expect(result.changedPages).toEqual([0, 1, 2]);
  });

  it('handles column breaks and in-place mutation with invalidate', () => {
    const p = paragraph('one');
    const d = multiDoc([section([p, columnBreak(), paragraph('two')], { columns: { count: 2 } })]);
    const engine = new LayoutEngine({ measurer });
    const before = engine.layout(d);
    p.content = [text(filler(20))];
    const result = engine.relayout(d, before, { from: 0 });
    expect(result.layout).toEqual(new LayoutEngine({ measurer }).layout(d));
  });
});
