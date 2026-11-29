import type { Mark, Node } from 'prosemirror-model';
import { isHistoryTransaction } from 'prosemirror-history';
import { EditorState, TextSelection, type Command, type Transaction } from 'prosemirror-state';
import { ReplaceStep, type Transform } from 'prosemirror-transform';
import { schema } from './schema';

/** Set on transactions that must not be recorded as changes (accepting and rejecting). */
export const UNTRACKED = 'wd-untracked';

/** A tracked insertion or deletion: neighbouring text with the same change mark. */
export interface Change {
  kind: 'insertion' | 'deletion';
  from: number;
  to: number;
  author: string;
  date: string | null;
}

const isChange = (mark: Mark) =>
  mark.type === schema.marks.insertion || mark.type === schema.marks.deletion;

export function isTracking(state: EditorState): boolean {
  return state.doc.attrs.trackChanges === true;
}

/** The tracked changes in document order. */
export function changesOf(doc: Node): Change[] {
  const out: Change[] = [];
  let last: { change: Change; mark: Mark } | undefined;
  doc.descendants((node, pos) => {
    if (!node.isInline) return true;
    const mark = node.marks.find(isChange);
    if (!mark) return false;
    if (last && last.change.to === pos && last.mark.eq(mark)) {
      last.change.to = pos + node.nodeSize;
      return false;
    }
    const change: Change = {
      kind: mark.type.name as Change['kind'],
      from: pos,
      to: pos + node.nodeSize,
      author: mark.attrs.author as string,
      date: mark.attrs.date as string | null,
    };
    out.push(change);
    last = { change, mark };
    return false;
  });
  return out;
}

const now = () => new Date().toISOString().replace(/\.\d+Z$/, 'Z');

/** Removes the inline content in [from, to) that carries `type` (newest positions first). */
function deleteMarked(tr: Transform, from: number, to: number, type: Mark['type']): void {
  const ranges: [number, number][] = [];
  tr.doc.nodesBetween(from, to, (node, pos) => {
    if (!node.isInline) return true;
    if (type.isInSet(node.marks))
      ranges.push([Math.max(pos, from), Math.min(pos + node.nodeSize, to)]);
    return false;
  });
  for (const [a, b] of ranges.reverse()) tr.delete(a, b);
}

/**
 * The change mark for [from, to): the same author's mark right next to it when there is one, so
 * typing a word, or holding Backspace, makes one change rather than one per second.
 */
function adjacent(
  doc: Node,
  from: number,
  to: number,
  type: Mark['type'],
  attrs: { author: string; date: string },
): Mark {
  const near = [doc.resolve(from).nodeBefore, doc.resolve(to).nodeAfter];
  for (const node of near) {
    const mark = node && type.isInSet(node.marks);
    if (mark && mark.attrs.author === attrs.author) return mark;
  }
  return type.create(attrs);
}

/**
 * Rewrites an edit as tracked changes while Track Changes is on: deleted text stays, marked as a
 * deletion (text the user had inserted is really removed), and new text is marked as an
 * insertion. Formatting and structure edits (splitting or joining paragraphs, lists, tables)
 * are applied as they are. shortcut: formatting changes and paragraph marks are not tracked;
 * add them if reviewers need to see them.
 */
export function trackTransaction(state: EditorState, tr: Transaction, author: string): Transaction {
  if (!tr.docChanged || !isTracking(state) || tr.getMeta(UNTRACKED) || isHistoryTransaction(tr)) {
    return tr;
  }
  if (!tr.steps.some((s) => s instanceof ReplaceStep)) return tr;
  const out = state.tr;
  const attrs = { author: author || 'Author', date: now() };
  const head = state.selection.empty ? state.selection.head : null;
  let cursor: number | null = null;
  tr.steps.forEach((step, i) => {
    // Step i is in the coordinates of tr.docs[i]; take it back to the start, then into `out`.
    const map = tr.mapping.slice(0, i).invert();
    map.appendMapping(out.mapping);
    if (!(step instanceof ReplaceStep)) {
      const mapped = step.map(map);
      if (mapped) out.step(mapped);
      return;
    }
    const json = step.toJSON() as { from: number; to: number };
    const from = map.map(json.from, -1);
    let to = Math.max(from, map.map(json.to, 1));
    const slice = step.slice;
    if (slice.size) {
      const size = out.doc.content.size;
      out.replace(to, to, slice);
      const end = to + out.doc.content.size - size;
      out.removeMark(to, end, schema.marks.deletion!);
      out.addMark(to, end, adjacent(out.doc, to, end, schema.marks.insertion!, attrs));
      cursor = end;
    }
    if (to > from) {
      const steps = out.steps.length;
      deleteMarked(out, from, to, schema.marks.insertion!);
      to = out.mapping.slice(steps).map(to);
      const deletion = adjacent(out.doc, from, to, schema.marks.deletion!, attrs);
      out.doc.nodesBetween(from, to, (node, pos) => {
        if (!node.isInline) return true;
        if (!schema.marks.deletion!.isInSet(node.marks)) {
          out.addMark(Math.max(pos, from), Math.min(pos + node.nodeSize, to), deletion);
        }
        return false;
      });
      // Backspace leaves the cursor before the deleted text, Delete after it.
      if (!slice.size) cursor = head === json.to && tr.steps.length === 1 ? from : to;
    }
  });
  if (cursor !== null) {
    const pos = Math.min(cursor, out.doc.content.size);
    out.setSelection(TextSelection.near(out.doc.resolve(pos), -1));
  }
  if (tr.scrolledIntoView) out.scrollIntoView();
  return out;
}

export const toggleTrackChanges: Command = (state, dispatch) => {
  dispatch?.(state.tr.setDocAttribute('trackChanges', !isTracking(state)));
  return true;
};

/** The changes the selection touches, or the one at the cursor. */
function targetChanges(state: EditorState): Change[] {
  const { from, to, empty } = state.selection;
  return changesOf(state.doc).filter((c) =>
    empty ? c.from <= from && from <= c.to : c.from < to && from < c.to,
  );
}

/** Accepts (keeps insertions, removes deletions) or rejects (the reverse) some changes. */
function resolve(accept: boolean, pick: (state: EditorState) => Change[]): Command {
  return (state, dispatch) => {
    const changes = pick(state);
    if (!changes.length) return false;
    if (dispatch) {
      const tr = state.tr.setMeta(UNTRACKED, true);
      for (const c of [...changes].reverse()) {
        const keep = (c.kind === 'insertion') === accept;
        const mark = c.kind === 'insertion' ? schema.marks.insertion! : schema.marks.deletion!;
        if (keep) tr.removeMark(c.from, c.to, mark);
        else tr.delete(c.from, c.to);
      }
      dispatch(tr.scrollIntoView());
    }
    return true;
  };
}

export const acceptChange = resolve(true, targetChanges);
export const rejectChange = resolve(false, targetChanges);
export const acceptAllChanges = resolve(true, (state) => changesOf(state.doc));
export const rejectAllChanges = resolve(false, (state) => changesOf(state.doc));

/** Selects the next (or previous) change after the cursor, wrapping around. */
export function gotoChange(direction: 1 | -1): Command {
  return (state, dispatch) => {
    const all = changesOf(state.doc);
    if (!all.length) return false;
    const pos = state.selection.from;
    const target =
      direction === 1
        ? (all.find((c) => c.from > pos) ?? all[0]!)
        : (all.findLast((c) => c.from < pos) ?? all.at(-1)!);
    dispatch?.(
      state.tr
        .setSelection(TextSelection.create(state.doc, target.from, target.to))
        .scrollIntoView(),
    );
    return true;
  };
}

/** The document with every change accepted, for formats that cannot hold tracked changes. */
export function withChangesAccepted(doc: Node): Node {
  let state = EditorState.create({ doc });
  acceptAllChanges(state, (tr) => (state = state.apply(tr)));
  return state.doc;
}
