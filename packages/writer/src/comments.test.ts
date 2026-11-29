import { OpcPackage, readDocx, writeDocx, type DocxParagraph } from '@workdeck/formats-ooxml';
import { EditorState, TextSelection, type Command } from 'prosemirror-state';
import { describe, expect, it } from 'vitest';
import {
  addComment,
  anchoredComments,
  commentAt,
  commentsOf,
  deleteAllComments,
  deleteComment,
  editComment,
  gotoComment,
} from './comments';
import { docToDocx, docxToDoc } from './io/docx';
import { schema } from './schema';
import { doc, docWith, m, p } from './test-utils';

function stateOf(node = doc(p('Hello brave new world')), from = 1, to = from) {
  return EditorState.create({ doc: node, selection: TextSelection.create(node, from, to) });
}

function apply(state: EditorState, command: Command): EditorState {
  let next = state;
  expect(command(state, (tr) => (next = state.apply(tr)))).toBe(true);
  return next;
}

const commented = (id: number, text: string) => m(['comment', { id }], text);
const comment = (id: number, text = '') => ({ id, author: 'Ada', text });

describe('comment commands', () => {
  it('comments on the selection with a new id, the author and a date', () => {
    let state = apply(stateOf(undefined, 7, 12), addComment('Ada'));
    state = apply(
      state.apply(state.tr.setSelection(TextSelection.create(state.doc, 1, 6))),
      addComment(''),
    );
    const comments = commentsOf(state.doc);
    expect(comments.map((c) => [c.id, c.author, c.text])).toEqual([
      [0, 'Ada', ''],
      [1, 'Author', ''],
    ]);
    expect(comments[0]!.date).toMatch(/^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\dZ$/);
    expect(anchoredComments(state.doc).map((a) => [a.comment.id, a.from, a.to])).toEqual([
      [1, 1, 6],
      [0, 7, 12],
    ]);
  });

  it('comments on the word at an empty cursor and selects it', () => {
    const state = apply(stateOf(undefined, 9), addComment('Ada'));
    const { from, to } = state.selection;
    expect(state.doc.textBetween(from, to)).toBe('brave');
    expect(anchoredComments(state.doc)[0]).toMatchObject({ from: 7, to: 12 });
  });

  it('refuses to comment on nothing', () => {
    expect(addComment('Ada')(stateOf(doc(p())))).toBe(false);
    expect(addComment('Ada')(stateOf(doc(p('a  b')), 3))).toBe(false);
  });

  it('keeps ids unique after deletions', () => {
    const node = docWith({ comments: [comment(4)] }, p(commented(4, 'Hello'), ' world'));
    const state = apply(stateOf(node, 7, 12), addComment('Ada'));
    expect(commentsOf(state.doc).map((c) => c.id)).toEqual([4, 5]);
  });

  it('edits only the named comment, and refuses an unknown id', () => {
    const node = docWith(
      { comments: [comment(0), comment(1)] },
      p(commented(0, 'a'), commented(1, 'b')),
    );
    const state = apply(stateOf(node), editComment(1, 'Fix this'));
    expect(commentsOf(state.doc).map((c) => c.text)).toEqual(['', 'Fix this']);
    expect(editComment(9, 'x')(state)).toBe(false);
  });

  it('deletes one comment and leaves overlapping ones', () => {
    const both = schema.text('mid', [
      schema.mark('comment', { id: 0 }),
      schema.mark('comment', { id: 1 }),
    ]);
    const node = docWith(
      { comments: [comment(0), comment(1)] },
      p(commented(0, 'one '), both, commented(1, ' two')),
    );
    const state = apply(stateOf(node), deleteComment(0));
    expect(commentsOf(state.doc).map((c) => c.id)).toEqual([1]);
    expect(anchoredComments(state.doc)).toMatchObject([{ comment: { id: 1 }, from: 5, to: 12 }]);
  });

  it('deletes the innermost comment at the cursor, or nothing outside comments', () => {
    const inner = schema.text('in', [
      schema.mark('comment', { id: 0 }),
      schema.mark('comment', { id: 1 }),
    ]);
    const node = docWith(
      { comments: [comment(0), comment(1)] },
      p(commented(0, 'outer '), inner, commented(0, ' outer'), ' free'),
    );
    expect(commentAt(stateOf(node, 8))?.comment.id).toBe(1);
    const state = apply(stateOf(node, 8), deleteComment());
    expect(commentsOf(state.doc).map((c) => c.id)).toEqual([0]);
    expect(deleteComment()(stateOf(node, 18))).toBe(false);
  });

  it('deletes every comment, anchored or not', () => {
    const node = docWith({ comments: [comment(0), comment(7)] }, p(commented(0, 'a'), 'b'));
    const state = apply(stateOf(node), deleteAllComments);
    expect(commentsOf(state.doc)).toEqual([]);
    expect(anchoredComments(state.doc)).toEqual([]);
    expect(deleteAllComments(state)).toBe(false);
  });

  it('moves to the next and previous comment, wrapping around', () => {
    const node = docWith(
      { comments: [comment(0), comment(1)] },
      p(commented(0, 'aa'), ' x ', commented(1, 'bb')),
    );
    let state = apply(stateOf(node, 1), gotoComment(1));
    expect([state.selection.from, state.selection.to]).toEqual([6, 8]);
    state = apply(state, gotoComment(1));
    expect(state.selection.from).toBe(1);
    state = apply(state, gotoComment(-1));
    expect(state.selection.from).toBe(6);
    expect(gotoComment(1)(stateOf())).toBe(false);
  });

  it('ignores marks whose comment is missing', () => {
    const node = docWith({ comments: [] }, p(commented(3, 'orphan')));
    expect(anchoredComments(node)).toEqual([]);
  });
});

const run = (text: string, comments?: number[]) => ({
  properties: {},
  content: [{ type: 'text' as const, text }],
  ...(comments ? { comments } : {}),
});
const para = (...runs: ReturnType<typeof run>[]): DocxParagraph => ({ type: 'paragraph', runs });
const xml = (bytes: Uint8Array, part: string) =>
  new TextDecoder().decode(OpcPackage.open(bytes).readPart(part));
const count = (s: string, re: RegExp) => s.match(re)?.length ?? 0;

/** A Word file: comment 0 spans paragraphs one and two, comment 1 is on paragraph three. */
function wordFile(): Uint8Array {
  return writeDocx({
    blocks: [
      para(run('One '), run('start', [0])),
      para(run('end', [0]), run(' two')),
      para(run('Three', [1])),
      para(run('Four')),
    ],
    comments: [
      { id: 0, author: 'Ada', text: 'Across' },
      { id: 1, author: 'Ada', text: 'Inside' },
    ],
  });
}

function edit(node: ReturnType<typeof docxToDoc>['doc'], command: Command) {
  return apply(EditorState.create({ doc: node }), command).doc;
}

describe('comments in docx', () => {
  it('round-trips comments on a new document', () => {
    const node = docWith(
      { comments: [{ id: 2, author: 'Ada', date: '2026-01-01T00:00:00Z', text: 'Hi\nthere' }] },
      p('a ', commented(2, 'b')),
      p(commented(2, 'c')),
    );
    const loaded = docxToDoc(docToDocx(node));
    expect(commentsOf(loaded.doc)).toEqual(commentsOf(node));
    expect(anchoredComments(loaded.doc)).toMatchObject([{ comment: { id: 2 }, from: 3, to: 7 }]);
  });

  it('does not write comments whose text is gone', () => {
    const node = docWith({ comments: [comment(0, 'lost')] }, p('plain'));
    const bytes = docToDocx(node);
    expect(OpcPackage.open(bytes).hasPart('/word/comments.xml')).toBe(false);
  });

  it('saves an untouched file with the same comments and markers', () => {
    const before = wordFile();
    const loaded = docxToDoc(before);
    const after = docToDocx(loaded.doc, {}, loaded.original);
    expect(xml(after, '/word/document.xml')).toBe(xml(before, '/word/document.xml'));
    expect(xml(after, '/word/comments.xml')).toBe(xml(before, '/word/comments.xml'));
  });

  it('rewrites every block of a comment when one is edited, with one set of markers', () => {
    const loaded = docxToDoc(wordFile());
    // Type into paragraph two, inside comment 0's range.
    const changed = edit(loaded.doc, (state, dispatch) => {
      dispatch?.(state.tr.insertText('!', 13));
      return true;
    });
    const after = docToDocx(changed, {}, loaded.original);
    const document = xml(after, '/word/document.xml');
    for (const marker of ['commentRangeStart', 'commentRangeEnd', 'commentReference']) {
      expect(count(document, new RegExp(`${marker} w:id="0"`, 'g'))).toBe(1);
      expect(count(document, new RegExp(`${marker} w:id="1"`, 'g'))).toBe(1);
    }
    const read = readDocx(after);
    expect(
      read.blocks.map((b) =>
        (b as DocxParagraph).runs.filter((r) => r.content.length).map((r) => r.comments),
      ),
    ).toEqual([[undefined, [0]], [[0], undefined], [[1]], [undefined]]);
    expect(read.comments?.map((c) => c.text)).toEqual(['Across', 'Inside']);
  });

  it('drops a deleted comment from the file', () => {
    const loaded = docxToDoc(wordFile());
    const after = docToDocx(edit(loaded.doc, deleteComment(1)), {}, loaded.original);
    expect(xml(after, '/word/document.xml')).not.toContain('w:id="1"');
    expect(readDocx(after).comments?.map((c) => c.id)).toEqual([0]);
  });

  it('adds a comment to a file that had none', () => {
    const before = writeDocx({ blocks: [para(run('Plain text'))] });
    const loaded = docxToDoc(before);
    const withComment = edit(loaded.doc, (state, dispatch) =>
      addComment('Ada')(
        state.apply(state.tr.setSelection(TextSelection.create(state.doc, 1, 6))),
        dispatch,
      ),
    );
    const after = docToDocx(withComment, {}, loaded.original);
    expect(readDocx(after).comments).toMatchObject([{ id: 0, author: 'Ada' }]);
    expect(xml(after, '/word/document.xml')).toContain('commentRangeStart w:id="0"');
  });

  it('keeps a comment without a range in an untouched paragraph', () => {
    const before = OpcPackage.open(
      writeDocx({
        blocks: [para(run('Pointed')), para(run('Edited'))],
        comments: [{ id: 0, author: 'Ada', text: 'Point' }],
      }),
    );
    const document = xml(before.save(), '/word/document.xml').replace(
      '<w:t>Pointed</w:t></w:r>',
      '<w:t>Pointed</w:t></w:r><w:r><w:commentReference w:id="0"/></w:r>',
    );
    before.writePart('/word/document.xml', document);
    const loaded = docxToDoc(before.save());
    const changed = edit(loaded.doc, (state, dispatch) => {
      dispatch?.(state.tr.insertText('!', state.doc.content.size - 1));
      return true;
    });
    const after = docToDocx(changed, {}, loaded.original);
    expect(xml(after, '/word/document.xml')).toContain('<w:commentReference w:id="0"/>');
    expect(readDocx(after).comments?.map((c) => c.text)).toEqual(['Point']);
  });
});
