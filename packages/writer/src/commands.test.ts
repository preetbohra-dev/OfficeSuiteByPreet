import { EditorState, TextSelection, type Command } from 'prosemirror-state';
import { describe, expect, it } from 'vitest';
import {
  alignmentAt,
  clearFormatting,
  decreaseIndent,
  fontSizeAt,
  increaseIndent,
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
import { doc, li, m, ol, p, pa, pageBreak, ul } from './test-utils';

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
