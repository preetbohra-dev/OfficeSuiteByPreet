import type { Node } from 'prosemirror-model';
import { TextSelection, type Command, type EditorState } from 'prosemirror-state';
import { schema, type Comment } from './schema';

/** A comment with the span of text it is about. */
export interface AnchoredComment {
  comment: Comment;
  from: number;
  to: number;
}

export function commentsOf(doc: Node): Comment[] {
  return doc.attrs.comments as Comment[];
}

/** Comments that still mark some text, in the order that text appears. */
export function anchoredComments(doc: Node): AnchoredComment[] {
  const spans = new Map<number, { from: number; to: number }>();
  doc.descendants((node, pos) => {
    for (const mark of node.marks) {
      if (mark.type !== schema.marks.comment) continue;
      const span = spans.get(mark.attrs.id as number);
      if (span) span.to = pos + node.nodeSize;
      else spans.set(mark.attrs.id as number, { from: pos, to: pos + node.nodeSize });
    }
  });
  const byId = new Map(commentsOf(doc).map((c) => [c.id, c]));
  return [...spans]
    .flatMap(([id, span]) => {
      const comment = byId.get(id);
      return comment ? [{ comment, ...span }] : [];
    })
    .sort((a, b) => a.from - b.from || a.comment.id - b.comment.id);
}

/** The innermost comment around the cursor (or the start of the selection). */
export function commentAt(state: EditorState): AnchoredComment | undefined {
  const pos = state.selection.from;
  return anchoredComments(state.doc)
    .filter((a) => a.from <= pos && pos <= a.to)
    .sort((a, b) => a.to - a.from - (b.to - b.from))[0];
}

/** The word around an empty cursor, like Word comments on when nothing is selected. */
function wordAround(state: EditorState): { from: number; to: number } | undefined {
  const { $from } = state.selection;
  // One character per inline node, so offsets line up with positions.
  const text = $from.parent.textBetween(0, $from.parent.content.size, '', '￼');
  let a = $from.parentOffset;
  let b = a;
  while (a > 0 && /[\p{L}\p{N}_'’-]/u.test(text[a - 1]!)) a--;
  while (b < text.length && /[\p{L}\p{N}_'’-]/u.test(text[b]!)) b++;
  return a < b ? { from: $from.start() + a, to: $from.start() + b } : undefined;
}

/** ISO 8601 to the second, as Word writes comment dates. */
const now = () => new Date().toISOString().replace(/\.\d+Z$/, 'Z');

/** Adds an empty comment on the selection, or on the word at the cursor. */
export function addComment(author: string): Command {
  return (state, dispatch) => {
    const sel = state.selection;
    const range = sel.empty ? wordAround(state) : { from: sel.from, to: sel.to };
    if (!range) return false;
    let hasText = false;
    state.doc.nodesBetween(range.from, range.to, (node) => {
      if (node.isInline) hasText = true;
      return !hasText;
    });
    if (!hasText) return false;
    if (dispatch) {
      const comments = commentsOf(state.doc);
      const id = comments.reduce((max, c) => Math.max(max, c.id), -1) + 1;
      const comment: Comment = { id, author: author || 'Author', date: now(), text: '' };
      const tr = state.tr
        .addMark(range.from, range.to, schema.marks.comment!.create({ id }))
        .setDocAttribute('comments', [...comments, comment]);
      dispatch(
        sel.empty ? tr.setSelection(TextSelection.create(tr.doc, range.from, range.to)) : tr,
      );
    }
    return true;
  };
}

export function editComment(id: number, text: string): Command {
  return (state, dispatch) => {
    const comments = commentsOf(state.doc);
    if (!comments.some((c) => c.id === id)) return false;
    dispatch?.(
      state.tr.setDocAttribute(
        'comments',
        comments.map((c) => (c.id === id ? { ...c, text } : c)),
      ),
    );
    return true;
  };
}

function removeComments(ids: number[]): Command {
  return (state, dispatch) => {
    if (!ids.length) return false;
    if (dispatch) {
      const tr = state.tr;
      for (const id of ids) {
        tr.removeMark(0, tr.doc.content.size, schema.marks.comment!.create({ id }));
      }
      const gone = new Set(ids);
      dispatch(
        tr.setDocAttribute(
          'comments',
          commentsOf(state.doc).filter((c) => !gone.has(c.id)),
        ),
      );
    }
    return true;
  };
}

/** Deletes the given comment, or the one at the cursor. */
export function deleteComment(id?: number): Command {
  return (state, dispatch) => {
    const target = id ?? commentAt(state)?.comment.id;
    return target !== undefined && removeComments([target])(state, dispatch);
  };
}

export const deleteAllComments: Command = (state, dispatch) =>
  removeComments(commentsOf(state.doc).map((c) => c.id))(state, dispatch);

/** Selects the text of the next (or previous) comment after the cursor, wrapping around. */
export function gotoComment(direction: 1 | -1): Command {
  return (state, dispatch) => {
    const all = anchoredComments(state.doc);
    if (!all.length) return false;
    const pos = state.selection.from;
    const target =
      direction === 1
        ? (all.find((a) => a.from > pos) ?? all[0]!)
        : (all.findLast((a) => a.from < pos) ?? all.at(-1)!);
    dispatch?.(
      state.tr
        .setSelection(TextSelection.create(state.doc, target.from, target.to))
        .scrollIntoView(),
    );
    return true;
  };
}
