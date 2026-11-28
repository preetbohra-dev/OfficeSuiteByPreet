import { LayoutEngine, MonospaceMeasurer, type Paragraph } from '@workdeck/writer-layout';
import { describe, expect, it } from 'vitest';
import { doc, docWith, li, m, p, pa, pageBreak, table, td, tr, ul } from '../test-utils';
import { DocumentAdapter, LIST_INDENT } from './adapter';
import { pageBreaks } from './pagination';

const engine = () => new LayoutEngine({ measurer: new MonospaceMeasurer() });

describe('document adapter', () => {
  it('resolves styles, direct formatting and marks into layout input', () => {
    const { layout, anchors } = new DocumentAdapter().adapt(
      doc(
        pa({ style: 'Heading1', align: 'center', spaceAfter: 4 }, 'Head'),
        p('a', m('bold', ['font_size', { size: 20 }], 'b'), m('superscript', 'c')),
      ),
    );
    const [head, body] = layout.sections[0]!.blocks as Paragraph[];
    expect(head!.style).toMatchObject({
      align: 'center',
      spaceBefore: 12,
      spaceAfter: 4,
      keepWithNext: true,
    });
    expect(head!.font).toMatchObject({ size: 16, bold: true });
    expect(body!.content).toEqual([
      { type: 'text', text: 'a' },
      { type: 'text', text: 'b', font: { bold: true, size: 20 } },
      { type: 'text', text: 'c', font: { size: 11 * 0.65 } },
    ]);
    expect(anchors.map((a) => a.anchor)).toEqual([0, 6]);
  });

  it('indents lists, anchors their first paragraph before the list and maps page setup', () => {
    const d = docWith(
      { pageWidth: 500, marginLeft: 50, marginRight: 50 },
      ul(li(p('one')), li(p('two'), ul(li(p('three'))))),
      table(tr(td(null, p('x')), td({ colwidth: [100] }, p('y')))),
    );
    const { layout, anchors } = new DocumentAdapter().adapt(d);
    const blocks = layout.sections[0]!.blocks;
    expect((blocks[0] as Paragraph).style!.indentLeft).toBe(LIST_INDENT);
    expect((blocks[2] as Paragraph).style!.indentLeft).toBe(2 * LIST_INDENT);
    expect(anchors[0]).toMatchObject({ kind: 'paragraph', anchor: 0, contentStart: 3 });
    // The second item anchors before its list_item.
    expect(anchors[1]!.anchor).toBe(d.resolve(anchors[1]!.contentStart).before(2));
    expect(blocks[3]).toMatchObject({ type: 'table', columns: [325, 75] });
    expect(layout.sections[0]!.page).toMatchObject({ width: 500, margins: { left: 50 } });
  });

  it('reuses converted blocks for unchanged nodes', () => {
    const adapter = new DocumentAdapter();
    const shared = p('same');
    const first = adapter.adapt(doc(shared, p('a')));
    const second = adapter.adapt(doc(shared, p('b')));
    expect(second.layout.sections[0]!.blocks[0]).toBe(first.layout.sections[0]!.blocks[0]);
    expect(second.layout.sections[0]!.blocks[1]).not.toBe(first.layout.sections[0]!.blocks[1]);
  });
});

describe('page breaks', () => {
  it('maps engine page starts to block and mid-paragraph positions', () => {
    // Monospace: Normal lines are 11 x 1.08pt tall; a 40pt-tall body holds 3 lines.
    const d = docWith(
      {
        pageHeight: 140,
        marginTop: 50,
        marginBottom: 50,
        pageWidth: 200,
        marginLeft: 20,
        marginRight: 20,
      },
      pa({ spaceAfter: 0 }, 'one'),
      pa({ spaceAfter: 0 }, 'two'),
      pa({ spaceAfter: 0 }, 'three'),
      pa({ spaceAfter: 0 }, 'four'),
      pageBreak(),
      pa({ spaceAfter: 0 }, 'x '.repeat(100)),
    );
    const { layout, anchors } = new DocumentAdapter().adapt(d);
    const result = engine().layout(layout);
    const breaks = pageBreaks(result, anchors);
    expect(breaks[0]).toEqual({ page: 1, pos: anchors[3]!.anchor, inline: false });
    expect(breaks[1]).toEqual({ page: 2, pos: anchors[5]!.anchor, inline: false });
    const inline = breaks.slice(2);
    expect(inline.length).toBeGreaterThan(0);
    for (const b of inline) {
      expect(b.inline).toBe(true);
      expect(b.pos).toBeGreaterThan(anchors[5]!.contentStart);
      // Breaks land at the start of a word.
      expect(d.textBetween(b.pos, b.pos + 1)).toBe('x');
    }
    expect(breaks.map((b) => b.page)).toEqual(breaks.map((_, i) => i + 1));
  });
});
