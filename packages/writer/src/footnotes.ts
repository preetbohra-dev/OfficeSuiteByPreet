import type { Node } from 'prosemirror-model';
import { TextSelection, type Command } from 'prosemirror-state';
import { schema } from './schema';

export interface FootnoteAt {
  /** Position of the reference in the document. */
  pos: number;
  /** 1-based number, from document order. */
  number: number;
  text: string;
}

export function footnotesOf(doc: Node): FootnoteAt[] {
  const out: FootnoteAt[] = [];
  doc.descendants((node, pos) => {
    if (node.type === schema.nodes.footnote) {
      out.push({ pos, number: out.length + 1, text: node.attrs.text as string });
    }
  });
  return out;
}

/** Inserts an empty footnote reference after the selection, with the cursor after it. */
export const insertFootnote: Command = (state, dispatch) => {
  const { $to } = state.selection;
  if (!$to.parent.inlineContent) return false;
  const node = schema.nodes.footnote!.create();
  if (!$to.parent.canReplaceWith($to.index(), $to.index(), node.type)) return false;
  if (dispatch) {
    const tr = state.tr.insert($to.pos, node);
    dispatch(tr.setSelection(TextSelection.create(tr.doc, $to.pos + 1)).scrollIntoView());
  }
  return true;
};

export function setFootnoteText(pos: number, text: string): Command {
  return (state, dispatch) => {
    const node = pos >= 0 && pos < state.doc.content.size ? state.doc.nodeAt(pos) : null;
    if (!node || node.type !== schema.nodes.footnote) return false;
    dispatch?.(state.tr.setNodeMarkup(pos, undefined, { ...node.attrs, text }));
    return true;
  };
}
