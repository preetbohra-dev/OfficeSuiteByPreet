import { EditorState, TextSelection, type Command } from 'prosemirror-state';
import { describe, expect, it } from 'vitest';
import {
  alignmentAt,
  clearFormatting,
  decreaseIndent,
  fontSizeAt,
  increaseIndent,
  insertTableOfContents,
  updateTableOfContents,
  MAX_LIST_DEPTH,
  insertPageBreak,
  insertTable,
  isMarkActive,
  nextFontSize,
  setAlignment,
  setLink,
  setMark,
  setOrientation,
  setPaperSize,
  setParagraphStyle,
  stepFontSize,
  styleAt,
  toggleBold,
  toggleList,
} from './commands';
import { createEditorState } from './editor';
import { A4, schema } from './schema';
import { doc, docWith, li, m, ol, p, pa, pageBreak, ul } from './test-utils';

function stateOf(d: ReturnType<typeof doc>, from = 1, to = from) {
  const state = createEditorState(d);
  return state.apply(state.tr.setSelection(TextSelection.create(state.doc, from, to)));
}

function apply(state: EditorState, command: Command): EditorState {
  let next = state;
  const ok = command(state, (tr) => (next = state.apply(tr)));
  expect(ok).toBe(true);
  return next;
}

describe('character formatting', () => {
  it('toggles bold over a selection', () => {
    const s = apply(stateOf(doc(p('hello world')), 1, 6), toggleBold);
    expect(s.doc.toJSON()).toEqual(doc(p(m('bold', 'hello'), ' world')).toJSON());
    expect(isMarkActive(s, schema.marks.bold!)).toBe(true);
    expect(apply(s, toggleBold).doc.toJSON()).toEqual(doc(p('hello world')).toJSON());
  });

  it('stores marks at an empty cursor', () => {
    const s = apply(stateOf(doc(p('x'))), setMark(schema.marks.font_size!, { size: 20 }));
    expect(fontSizeAt(s)).toBe(20);
    const typed = s.apply(s.tr.insertText('y'));
    expect(typed.doc.toJSON()).toEqual(doc(p(m(['font_size', { size: 20 }], 'y'), 'x')).toJSON());
  });

  it('grows and shrinks along Word steps, per run', () => {
    expect(nextFontSize(11, 1)).toBe(12);
    expect(nextFontSize(12, 1)).toBe(14);
    expect(nextFontSize(72, 1)).toBe(82);
    expect(nextFontSize(8, -1)).toBe(7);
    const d = doc(p('a', m(['font_size', { size: 20 }], 'b')));
    const s = apply(stateOf(d, 1, 3), stepFontSize(1));
    expect(s.doc.toJSON()).toEqual(
      doc(p(m(['font_size', { size: 12 }], 'a'), m(['font_size', { size: 22 }], 'b'))).toJSON(),
    );
  });

  it('uses the paragraph style size when there is no size mark', () => {
    expect(fontSizeAt(stateOf(doc(pa({ style: 'Heading1' }, 'H'))))).toBe(16);
  });

  it('clears formatting but keeps links', () => {
    const d = doc(
      pa({ style: 'Heading1', align: 'center' }, m('bold', ['link', { href: 'x' }], 'ab')),
    );
    const s = apply(stateOf(d, 1, 3), clearFormatting);
    expect(s.doc.toJSON()).toEqual(doc(p(m(['link', { href: 'x' }], 'ab'))).toJSON());
  });

  it('adds, inserts and removes links', () => {
    let s = apply(stateOf(doc(p('site')), 1, 5), setLink('https://a.example'));
    expect(s.doc.toJSON()).toEqual(
      doc(p(m(['link', { href: 'https://a.example' }], 'site'))).toJSON(),
    );
    s = apply(s.apply(s.tr.setSelection(TextSelection.create(s.doc, 3))), setLink(null));
    expect(s.doc.toJSON()).toEqual(doc(p('site')).toJSON());
    s = apply(stateOf(doc(p('')), 1), setLink('https://b.example'));
    expect(s.doc.textContent).toBe('https://b.example');
  });
});

describe('paragraph formatting', () => {
  it('sets alignment on every selected paragraph', () => {
    const s = apply(stateOf(doc(p('a'), p('b')), 1, 4), setAlignment('center'));
    expect(s.doc.child(0).attrs.align).toBe('center');
    expect(s.doc.child(1).attrs.align).toBe('center');
    expect(alignmentAt(s)).toBe('center');
    expect(apply(s, setAlignment('left')).doc.child(0).attrs.align).toBeNull();
  });

  it('applies styles', () => {
    const s = apply(stateOf(doc(p('a'))), setParagraphStyle('Heading2'));
    expect(styleAt(s)).toBe('Heading2');
  });

  it('indents and outdents paragraphs in 0.5" steps', () => {
    let s = apply(stateOf(doc(p('a'))), increaseIndent);
    s = apply(s, increaseIndent);
    expect(s.doc.child(0).attrs.indentLeft).toBe(72);
    s = apply(apply(s, decreaseIndent), decreaseIndent);
    expect(s.doc.child(0).attrs.indentLeft).toBeNull();
    expect(decreaseIndent(s)).toBe(false);
  });

  it('never indents text past the right margin', () => {
    // Letter, 1" margins: a 468pt column; at least 72pt of line must remain.
    let s = stateOf(doc(p('a')));
    for (let i = 0; i < 30 && increaseIndent(s); i++) s = apply(s, increaseIndent);
    expect(s.doc.child(0).attrs.indentLeft).toBe(396);
    expect(increaseIndent(s)).toBe(false);
    s = apply(s, decreaseIndent);
    expect(s.doc.child(0).attrs.indentLeft).toBe(360);
  });

  it('counts first-line and right indents and the page width against the limit', () => {
    let s = stateOf(doc(pa({ firstLine: 36, indentRight: 36 }, 'a')));
    for (let i = 0; i < 30 && increaseIndent(s); i++) s = apply(s, increaseIndent);
    expect(s.doc.child(0).attrs.indentLeft).toBe(468 - 36 - 36 - 72);

    const narrow = docWith({ pageWidth: 300, marginLeft: 72, marginRight: 72 }, p('a'));
    let n = stateOf(narrow);
    for (let i = 0; i < 10 && increaseIndent(n); i++) n = apply(n, increaseIndent);
    expect(n.doc.child(0).attrs.indentLeft).toBe(300 - 144 - 72);
  });

  it('refuses to indent when the column is already too narrow', () => {
    const tiny = docWith({ pageWidth: 200, marginLeft: 72, marginRight: 72 }, p('a'));
    expect(increaseIndent(stateOf(tiny))).toBe(false);
  });

  it('stops nesting lists at nine levels', () => {
    // A list nested `levels` deep whose innermost list has two items.
    const nestedList = (levels: number): ReturnType<typeof ul> =>
      levels === 1 ? ul(li(p('a')), li(p('b'))) : ul(li(p('x'), nestedList(levels - 1)));
    const cursorAtEnd = (d: ReturnType<typeof doc>) => {
      const s = createEditorState(d);
      return s.apply(s.tr.setSelection(TextSelection.atEnd(s.doc)));
    };
    const depthOf = (s: EditorState) => {
      let depth = 0;
      const { $from } = s.selection;
      for (let d = $from.depth; d > 0; d--) if ($from.node(d).type.name === 'list_item') depth++;
      return depth;
    };
    const eight = cursorAtEnd(doc(nestedList(MAX_LIST_DEPTH - 1)));
    expect(depthOf(apply(eight, increaseIndent))).toBe(MAX_LIST_DEPTH);
    const nine = cursorAtEnd(doc(nestedList(MAX_LIST_DEPTH)));
    expect(depthOf(nine)).toBe(MAX_LIST_DEPTH);
    expect(increaseIndent(nine)).toBe(false);
  });
});

describe('lists', () => {
  it('wraps, switches and unwraps lists', () => {
    let s = apply(stateOf(doc(p('a'))), toggleList(schema.nodes.bullet_list!));
    expect(s.doc.toJSON()).toEqual(doc(ul(li(p('a')))).toJSON());
    s = apply(s, toggleList(schema.nodes.ordered_list!));
    expect(s.doc.toJSON()).toEqual(doc(ol(1, li(p('a')))).toJSON());
    s = apply(s, toggleList(schema.nodes.ordered_list!));
    expect(s.doc.toJSON()).toEqual(doc(p('a')).toJSON());
  });

  it('indents list items by nesting them', () => {
    const d = doc(ul(li(p('a')), li(p('b'))));
    const s = apply(stateOf(d, 8), increaseIndent);
    expect(s.doc.toJSON()).toEqual(doc(ul(li(p('a'), ul(li(p('b')))))).toJSON());
  });
});

describe('inserting', () => {
  it('inserts a page break and moves to the next paragraph', () => {
    const s = apply(stateOf(doc(p('ab')), 2), insertPageBreak);
    expect(s.doc.toJSON()).toEqual(doc(p('a'), pageBreak(), p('b')).toJSON());
    expect(s.selection.$from.parent.textContent).toBe('b');
  });

  it('inserts a table with the cursor in the first cell', () => {
    const s = apply(stateOf(doc(p('')), 1), insertTable(2, 3));
    const table = s.doc.firstChild!;
    expect(table.type.name).toBe('table');
    expect(table.childCount).toBe(2);
    expect(table.firstChild!.childCount).toBe(3);
    expect(s.selection.$from.node(-1).type.name).toBe('table_cell');
    expect(s.doc.lastChild!.type.name).toBe('paragraph');
  });
});

describe('page setup', () => {
  it('swaps size and margins for landscape and keeps orientation when changing paper', () => {
    let s = apply(stateOf(doc(p('a'))), setOrientation('landscape'));
    expect(s.doc.attrs.pageWidth).toBe(792);
    expect(s.doc.attrs.pageHeight).toBe(612);
    s = apply(s, setPaperSize(A4));
    expect(s.doc.attrs.pageWidth).toBe(A4.height);
    expect(s.doc.attrs.pageHeight).toBe(A4.width);
  });
});

describe('table of contents', () => {
  // Page 1 before position 20, page 2 after: enough to see page numbers come from the layout.
  const pageOf = (pos: number) => (pos < 20 ? 1 : 2);
  const headings = () =>
    doc(
      pa({ style: 'Heading1' }, 'Intro'),
      p('Some body text here'),
      pa({ style: 'Heading2' }, 'Details'),
      pa({ style: 'Heading3' }, 'Deep'),
      pa({ style: 'Heading1' }, '   '),
    );
  const entries = (s: EditorState) => {
    const out: string[] = [];
    s.doc.descendants((n) => {
      if (n.type.name === 'toc') {
        n.forEach((e) => out.push(`${e.attrs.style}:${e.textContent}`));
        return false;
      }
      return true;
    });
    return out;
  };

  it('lists headings 1-3 with their pages, skipping empty ones', () => {
    const s = apply(stateOf(headings()), insertTableOfContents(pageOf));
    expect(entries(s)).toEqual(['TOC1:Intro1', 'TOC2:Details2', 'TOC3:Deep2']);
  });

  it('updates in place and never lists its own entries', () => {
    let s = apply(stateOf(headings()), insertTableOfContents(pageOf));
    // Rename the first heading (the table was inserted before it, at the cursor).
    let headingPos = -1;
    s.doc.descendants((n, pos) => {
      if (headingPos < 0 && n.attrs.style === 'Heading1' && n.textContent === 'Intro')
        headingPos = pos;
      return n.type.name !== 'toc';
    });
    s = s.apply(s.tr.insertText('Overview', headingPos + 1, headingPos + 6));
    s = apply(s, updateTableOfContents(pageOf));
    s = apply(s, updateTableOfContents(pageOf));
    expect(entries(s).map((e) => e.replace(/\d$/, ''))).toEqual([
      'TOC1:Overview',
      'TOC2:Details',
      'TOC3:Deep',
    ]);
  });

  it('says when there are no headings, and Update needs a table', () => {
    const plain = stateOf(doc(p('No headings at all')));
    expect(updateTableOfContents(pageOf)(plain)).toBe(false);
    expect(entries(apply(plain, insertTableOfContents(pageOf)))).toEqual([
      'Normal:No table of contents entries found.',
    ]);
  });
});
