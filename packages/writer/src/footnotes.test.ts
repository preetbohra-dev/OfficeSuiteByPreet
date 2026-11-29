import { readDocx, writeDocx, type DocxParagraph } from '@workdeck/formats-ooxml';
import type { Paragraph } from '@workdeck/writer-layout';
import { EditorState, TextSelection, type Command } from 'prosemirror-state';
import { describe, expect, it } from 'vitest';
import { footnotesOf, insertFootnote, setFootnoteText } from './footnotes';
import { docToDocx, docxToDoc } from './io/docx';
import { DocumentAdapter } from './layout/adapter';
import { schema } from './schema';
import { doc, p, table, td, tr } from './test-utils';

const note = (text: string, id: number | null = null) =>
  schema.nodes.footnote!.create({ id, text });

function apply(state: EditorState, command: Command): EditorState {
  let next = state;
  expect(command(state, (t) => (next = state.apply(t)))).toBe(true);
  return next;
}

const at = (node = doc(p('Hello world')), from = 6, to = from) =>
  EditorState.create({ doc: node, selection: TextSelection.create(node, from, to) });

describe('footnote commands', () => {
  it('inserts a note after the selection and puts the cursor after it', () => {
    const state = apply(at(undefined, 1, 6), insertFootnote);
    expect(footnotesOf(state.doc)).toEqual([{ pos: 6, number: 1, text: '' }]);
    expect(state.selection.from).toBe(7);
    expect(state.doc.textContent).toBe('Hello world');
  });

  it('numbers notes in document order, including in tables', () => {
    const node = doc(
      p('a', note('one')),
      table(tr(td(null, p('b', note('two'))))),
      p(note('three')),
    );
    expect(footnotesOf(node).map((n) => [n.number, n.text])).toEqual([
      [1, 'one'],
      [2, 'two'],
      [3, 'three'],
    ]);
  });

  it('sets a note text, and refuses positions that are not notes', () => {
    const state = apply(at(doc(p('a', note('old'))), 1), setFootnoteText(2, 'new'));
    expect(footnotesOf(state.doc)[0]!.text).toBe('new');
    expect(setFootnoteText(1, 'x')(state)).toBe(false);
    expect(setFootnoteText(999, 'x')(state)).toBe(false);
  });
});

describe('footnote commands', () => {
  it('inserts a note after the selection and puts the cursor after it', () => {
    const state = apply(at(undefined, 1, 6), insertFootnote);
    expect(footnotesOf(state.doc)).toEqual([{ pos: 6, number: 1, text: '' }]);
    expect(state.selection.from).toBe(7);
    expect(state.doc.textContent).toBe('Hello world');
  });

  it('numbers notes in document order, including in tables', () => {
    const node = doc(
      p('a', note('one')),
      table(tr(td(null, p('b', note('two'))))),
      p(note('three')),
    );
    expect(footnotesOf(node).map((n) => [n.number, n.text])).toEqual([
      [1, 'one'],
      [2, 'two'],
      [3, 'three'],
    ]);
  });

  it('sets a note text, and refuses positions that are not notes', () => {
    const state = apply(at(doc(p('a', note('old'))), 1), setFootnoteText(2, 'new'));
    expect(footnotesOf(state.doc)[0]!.text).toBe('new');
    expect(setFootnoteText(1, 'x')(state)).toBe(false);
    expect(setFootnoteText(999, 'x')(state)).toBe(false);
  });

  it('cannot insert where there is no text, such as a selected page break', () => {
    const node = doc(p('a'), schema.nodes.page_break!.create());
    const state = EditorState.create({ doc: node });
    const onBreak = state.apply(
      state.tr.setSelection(
        // NodeSelection of the page break: its $to sits in the doc, not a paragraph.
        TextSelection.near(node.resolve(node.content.size)),
      ),
    );
    expect(insertFootnote(onBreak)).toBe(onBreak.selection.$to.parent.inlineContent);
  });
});

describe('footnotes in layout and docx', () => {
  it('gives the layout engine each note at its offset in the paragraph', () => {
    const { layout } = new DocumentAdapter().adapt(doc(p('ab', note('First\nSecond'), 'c')));
    const para = layout.sections[0]!.blocks[0] as Paragraph;
    expect(para.content.map((c) => (c.type === 'text' ? c.text : '')).join('')).toBe('ab0c');
    expect(para.footnotes).toHaveLength(1);
    expect(para.footnotes![0]!.offset).toBe(2);
    expect(para.footnotes![0]!.content.map((c) => c.content)).toEqual([
      [{ type: 'text', text: '00 First' }],
      [{ type: 'text', text: 'Second' }],
    ]);
  });

  it('round-trips notes through a new docx', () => {
    const loaded = docxToDoc(docToDocx(doc(p('a', note('one')), p(note('two\nlines')))));
    expect(footnotesOf(loaded.doc).map((n) => n.text)).toEqual(['one', 'two\nlines']);
  });

  it('gives pasted copies their own id and keeps ids in untouched paragraphs', () => {
    const before = writeDocx({
      blocks: [
        { type: 'paragraph', runs: [{ properties: {}, content: [{ type: 'footnote', id: 5 }] }] },
        { type: 'paragraph', runs: [{ properties: {}, content: [{ type: 'text', text: 'x' }] }] },
      ],
      footnotes: [{ id: 5, text: 'Kept' }],
    });
    const loaded = docxToDoc(before);
    // Copy the note into the second paragraph, as a paste would (same id and text).
    const copy = loaded.doc.firstChild!.firstChild!;
    const state = EditorState.create({ doc: loaded.doc });
    const edited = state.apply(state.tr.insert(state.doc.content.size - 1, copy)).doc;
    const after = docToDocx(edited, {}, loaded.original);
    const read = readDocx(after);
    expect(read.footnotes).toEqual([
      { id: 5, text: 'Kept' },
      { id: 6, text: 'Kept' },
    ]);
    const ids = read.blocks.map((b) =>
      (b as DocxParagraph).runs.flatMap((r) => r.content).find((c) => c.type === 'footnote'),
    );
    expect(ids).toEqual([
      { type: 'footnote', id: 5 },
      { type: 'footnote', id: 6 },
    ]);
  });

  it('drops a deleted note from the file', () => {
    const before = writeDocx({
      blocks: [
        { type: 'paragraph', runs: [{ properties: {}, content: [{ type: 'footnote', id: 1 }] }] },
      ],
      footnotes: [{ id: 1, text: 'Gone' }],
    });
    const loaded = docxToDoc(before);
    const state = EditorState.create({ doc: loaded.doc });
    const edited = state.apply(state.tr.delete(1, 2)).doc;
    expect(readDocx(docToDocx(edited, {}, loaded.original)).footnotes).toEqual([]);
  });
});
