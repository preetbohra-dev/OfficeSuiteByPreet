import type { Node } from 'prosemirror-model';
import {
  Plugin,
  PluginKey,
  TextSelection,
  type Command,
  type EditorState,
  type Transaction,
} from 'prosemirror-state';
import { Decoration, DecorationSet } from 'prosemirror-view';

export interface FindOptions {
  caseSensitive?: boolean;
  wholeWord?: boolean;
}

export interface Match {
  from: number;
  to: number;
}

const escapeRegExp = (s: string) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');

/** All matches of `query` in document order. Matches never cross paragraph boundaries. */
export function findMatches(doc: Node, query: string, options: FindOptions = {}): Match[] {
  if (!query) return [];
  const flags = options.caseSensitive ? 'gu' : 'giu';
  const body = escapeRegExp(query);
  const re = new RegExp(
    options.wholeWord ? `(?<![\\p{L}\\p{N}_])${body}(?![\\p{L}\\p{N}_])` : body,
    flags,
  );
  const out: Match[] = [];
  doc.descendants((node, pos) => {
    if (!node.isTextblock) return true;
    // One character per position: text as is, every inline leaf as U+FFFC.
    const text = node.textBetween(0, node.content.size, undefined, '￼');
    for (const m of text.matchAll(re)) {
      if (!m[0].length) continue;
      out.push({ from: pos + 1 + m.index, to: pos + 1 + m.index + m[0].length });
    }
    return false;
  });
  return out;
}

interface FindState {
  query: string;
  options: FindOptions;
  matches: Match[];
  /** Index of the match the selection is on, or -1. */
  current: number;
}

export const findKey = new PluginKey<FindState>('wd-find');

type FindMeta = { query: string; options: FindOptions };

function currentIndex(matches: Match[], state: { selection: { from: number; to: number } }) {
  return matches.findIndex((m) => m.from === state.selection.from && m.to === state.selection.to);
}

export function findPlugin(): Plugin<FindState> {
  return new Plugin<FindState>({
    key: findKey,
    state: {
      init: () => ({ query: '', options: {}, matches: [], current: -1 }),
      apply(tr, prev, _old, state) {
        const meta = tr.getMeta(findKey) as FindMeta | undefined;
        const query = meta ? meta.query : prev.query;
        const options = meta ? meta.options : prev.options;
        if (!meta && !tr.docChanged && !tr.selectionSet) return prev;
        const matches =
          meta || tr.docChanged ? findMatches(state.doc, query, options) : prev.matches;
        return { query, options, matches, current: currentIndex(matches, state) };
      },
    },
    props: {
      decorations(state) {
        const find = findKey.getState(state);
        if (!find?.matches.length) return null;
        return DecorationSet.create(
          state.doc,
          find.matches.map((m, i) =>
            Decoration.inline(m.from, m.to, {
              class: i === find.current ? 'wd-find-match wd-find-current' : 'wd-find-match',
            }),
          ),
        );
      },
    },
  });
}

export function setFindQuery(tr: Transaction, query: string, options: FindOptions): Transaction {
  return tr.setMeta(findKey, { query, options } satisfies FindMeta);
}

export function findState(state: EditorState): FindState | undefined {
  return findKey.getState(state);
}

/** Selects the next (or previous) match after the selection, wrapping around. */
export function findNext(direction: 1 | -1 = 1): Command {
  return (state, dispatch) => {
    const matches = findKey.getState(state)?.matches ?? [];
    if (!matches.length) return false;
    const { from, to } = state.selection;
    const match =
      direction > 0
        ? (matches.find((m) => m.from >= to && !(m.from === from && m.to === to)) ?? matches[0]!)
        : ([...matches].reverse().find((m) => m.to <= from) ?? matches.at(-1)!);
    if (dispatch) {
      dispatch(
        state.tr
          .setSelection(TextSelection.create(state.doc, match.from, match.to))
          .scrollIntoView(),
      );
    }
    return true;
  };
}

/** Replaces the selected match (or selects the next one first, like Word). */
export function replaceNext(replacement: string): Command {
  return (state, dispatch) => {
    const find = findKey.getState(state);
    if (!find?.matches.length) return false;
    const match = find.matches[currentIndex(find.matches, state)];
    if (!match) return findNext(1)(state, dispatch);
    if (dispatch) {
      const tr = state.tr.insertText(replacement, match.from, match.to);
      const after = tr.mapping.map(match.to);
      const next = findMatches(tr.doc, find.query, find.options).find((m) => m.from >= after);
      if (next) tr.setSelection(TextSelection.create(tr.doc, next.from, next.to));
      dispatch(tr.scrollIntoView());
    }
    return true;
  };
}

/** Replaces every match; returns the number replaced through `onCount`. */
export function replaceAll(replacement: string, onCount?: (n: number) => void): Command {
  return (state, dispatch) => {
    const matches = findKey.getState(state)?.matches ?? [];
    onCount?.(matches.length);
    if (!matches.length) return false;
    if (dispatch) {
      const tr = state.tr;
      for (const m of [...matches].reverse()) tr.insertText(replacement, m.from, m.to);
      dispatch(tr);
    }
    return true;
  };
}
