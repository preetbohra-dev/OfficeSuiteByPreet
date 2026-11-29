import { readDocx, type DocxParagraph } from '@workdeck/formats-ooxml';
import { history, undo } from 'prosemirror-history';
import { Slice } from 'prosemirror-model';
import { EditorState, TextSelection, type Command, type Transaction } from 'prosemirror-state';
import { describe, expect, it } from 'vitest';
import { docToDocx, docxToDoc } from './io/docx';
import { serializeDocument } from './io';
import { schema } from './schema';
import { doc, docWith, p } from './test-utils';
import {
  acceptAllChanges,
  acceptChange,
  changesOf,
  gotoChange,
  rejectAllChanges,
  rejectChange,
  toggleTrackChanges,
  trackTransaction,
  withChangesAccepted,
} from './track';

/** An editor that records changes like WriterApp does. */
function editor(text = 'Hello world', cursor = 6, tracking = true) {
  const node = docWith({ trackChanges: tracking }, p(text));
  let state = EditorState.create({
    doc: node,
    selection: TextSelection.create(node, cursor),
    plugins: [history()],
  });
  const dispatch = (tr: Transaction) => (state = state.apply(trackTransaction(state, tr, 'Ada')));
  return {
    get state() {
      return state;
    },
    dispatch,
    run: (command: Command) => command(state, dispatch),
    select: (from: number, to = from) =>
      dispatch(state.tr.setSelection(TextSelection.create(state.doc, from, to))),
  };
}

const kinds = (state: EditorState) =>
  changesOf(state.doc).map((c) => [c.kind, state.doc.textBetween(c.from, c.to), c.author]);

describe('recording changes', () => {
  it('marks typed text as an insertion by the author, with a date', () => {
    const ed = editor('Hello world', 7);
    ed.dispatch(ed.state.tr.insertText('big '));
    expect(ed.state.doc.textContent).toBe('Hello big world');
    expect(kinds(ed.state)).toEqual([['insertion', 'big ', 'Ada']]);
    expect(changesOf(ed.state.doc)[0]!.date).toMatch(/^\d{4}-\d\d-\d\dT/);
    expect(ed.state.selection.head).toBe(11);
  });

  it('keeps deleted text marked, moving the cursor like Backspace and Delete', () => {
    const ed = editor();
    ed.dispatch(ed.state.tr.delete(5, 6)); // Backspace at 6
    expect(ed.state.doc.textContent).toBe('Hello world');
    expect(kinds(ed.state)).toEqual([['deletion', 'o', 'Ada']]);
    expect(ed.state.selection.head).toBe(5);
    ed.select(7);
    ed.dispatch(ed.state.tr.delete(7, 8)); // Delete at 7
    expect(ed.state.selection.head).toBe(8);
    expect(kinds(ed.state).map((k) => k[1])).toEqual(['o', 'w']);
  });

  it('replaces a selection with a deletion followed by an insertion', () => {
    const ed = editor('Hello world', 1);
    ed.select(1, 6);
    ed.dispatch(ed.state.tr.insertText('Hi'));
    expect(ed.state.doc.textContent).toBe('HelloHi world');
    expect(kinds(ed.state)).toEqual([
      ['deletion', 'Hello', 'Ada'],
      ['insertion', 'Hi', 'Ada'],
    ]);
    expect(ed.state.selection.head).toBe(8);
  });

  it('really removes text the author had inserted, and leaves old deletions alone', () => {
    const ed = editor();
    ed.dispatch(ed.state.tr.insertText('abc'));
    ed.dispatch(ed.state.tr.delete(7, 9)); // "bc"
    expect(ed.state.doc.textContent).toBe('Helloa world');
    ed.select(1, 4);
    ed.dispatch(ed.state.tr.delete(1, 4));
    ed.select(1, 6);
    ed.dispatch(ed.state.tr.delete(1, 6));
    expect(kinds(ed.state)).toEqual([
      ['deletion', 'Hello', 'Ada'],
      ['insertion', 'a', 'Ada'],
    ]);
  });

  it('marks pasted paragraphs as insertions', () => {
    const ed = editor();
    const slice = new Slice(doc(p('one'), p('two')).content, 1, 1);
    ed.dispatch(ed.state.tr.replaceSelection(slice));
    expect(ed.state.doc.childCount).toBe(2);
    expect(kinds(ed.state).map((k) => [k[0], k[1]])).toEqual([
      ['insertion', 'one'],
      ['insertion', 'two'],
    ]);
  });

  it('extends the same author’s neighbouring change instead of starting a new one', () => {
    const old = (author: string) =>
      schema.marks.insertion!.create({ author, date: '2020-01-01T00:00:00Z' });
    const node = docWith(
      { trackChanges: true },
      p(schema.text('ab', [old('Ada')]), schema.text('cd', [old('Bob')])),
    );
    let state = EditorState.create({ doc: node, selection: TextSelection.create(node, 3) });
    state = state.apply(trackTransaction(state, state.tr.insertText('x'), 'Ada'));
    expect(changesOf(state.doc).map((c) => [state.doc.textBetween(c.from, c.to), c.date])).toEqual([
      ['abx', '2020-01-01T00:00:00Z'],
      ['cd', '2020-01-01T00:00:00Z'],
    ]);
    state = state.apply(trackTransaction(state, state.tr.insertText('y', 6), 'Ada'));
    expect(changesOf(state.doc).at(-1)!.author).toBe('Ada');
    expect(changesOf(state.doc).at(-1)!.date).not.toBe('2020-01-01T00:00:00Z');
  });

  it('does not track when off, on undo, or for formatting', () => {
    const off = editor('Hello world', 6, false);
    off.dispatch(off.state.tr.delete(1, 6));
    expect(off.state.doc.textContent).toBe(' world');

    const ed = editor();
    ed.dispatch(ed.state.tr.insertText('x'));
    ed.run(undo);
    expect(ed.state.doc.textContent).toBe('Hello world');
    expect(changesOf(ed.state.doc)).toEqual([]);

    ed.dispatch(ed.state.tr.addMark(1, 6, schema.marks.bold!.create()));
    expect(changesOf(ed.state.doc)).toEqual([]);
  });

  it('turns tracking on and off as an undoable document setting', () => {
    const ed = editor('a', 1, false);
    ed.run(toggleTrackChanges);
    expect(ed.state.doc.attrs.trackChanges).toBe(true);
    ed.run(undo);
    expect(ed.state.doc.attrs.trackChanges).toBe(false);
  });
});

describe('reviewing changes', () => {
  function reviewed() {
    const ed = editor('Hello world', 7);
    ed.dispatch(ed.state.tr.insertText('big ')); // insertion at 7..11
    ed.select(1, 6);
    ed.dispatch(ed.state.tr.delete(1, 6)); // deletion of "Hello"
    return ed;
  }

  it('accepts and rejects the change at the cursor without recording it', () => {
    let ed = reviewed();
    ed.select(8);
    expect(ed.run(acceptChange)).toBe(true);
    expect(kinds(ed.state).map((k) => k[0])).toEqual(['deletion']);
    expect(ed.state.doc.textContent).toBe('Hello big world');
    ed.select(2);
    ed.run(acceptChange);
    expect(ed.state.doc.textContent).toBe(' big world');

    ed = reviewed();
    ed.select(8);
    ed.run(rejectChange);
    ed.select(2);
    ed.run(rejectChange);
    expect(ed.state.doc.textContent).toBe('Hello world');
    expect(changesOf(ed.state.doc)).toEqual([]);
  });

  it('accepts or rejects everything, and refuses when there is nothing to review', () => {
    const ed = reviewed();
    ed.run(acceptAllChanges);
    expect(ed.state.doc.textContent).toBe(' big world');
    expect(ed.run(acceptAllChanges)).toBe(false);
    expect(ed.run(rejectChange)).toBe(false);

    const other = reviewed();
    other.run(rejectAllChanges);
    expect(other.state.doc.textContent).toBe('Hello world');
  });

  it('moves between changes, wrapping around', () => {
    const ed = reviewed();
    ed.select(14);
    ed.run(gotoChange(1));
    expect(ed.state.selection.from).toBe(1);
    ed.run(gotoChange(1));
    expect(ed.state.selection.from).toBe(7);
    ed.run(gotoChange(-1));
    expect(ed.state.selection.from).toBe(1);
    expect(gotoChange(1)(editor().state)).toBe(false);
  });

  it('saves text and Markdown as accepted, docx with the changes', () => {
    const ed = reviewed();
    expect(withChangesAccepted(ed.state.doc).textContent).toBe(' big world');
    const txt = new TextDecoder().decode(serializeDocument(ed.state.doc, 'txt', {}));
    expect(txt.trim()).toBe('big world');

    const loaded = docxToDoc(docToDocx(ed.state.doc));
    expect(loaded.doc.attrs.trackChanges).toBe(true);
    expect(kinds(EditorState.create({ doc: loaded.doc }))).toEqual(kinds(ed.state));
    const runs = (readDocx(docToDocx(ed.state.doc)).blocks[0] as DocxParagraph).runs;
    expect(runs.map((r) => r.revision?.kind)).toEqual(['delete', undefined, 'insert', undefined]);
  });
});
