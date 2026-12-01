import { Assistant } from '@workdeck/ui';
import { Fragment, Slice } from 'prosemirror-model';
import { TextSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { useRef } from 'react';
import type { AssistantAction, EditorHost } from '../host';
import { schema } from '../schema';

export interface AssistantPaneProps {
  view: EditorView | null;
  open: boolean;
  onOpen(): void;
  onClose(): void;
  assistant: NonNullable<EditorHost['assistant']>;
}

const ACTIONS: [AssistantAction, string][] = [
  ['improve', 'Improve writing'],
  ['shorter', 'Make shorter'],
  ['fix', 'Fix spelling & grammar'],
  ['summarize', 'Summarize'],
];

/** Paragraphs of plain text as a slice, so line breaks become paragraphs. */
function textSlice(text: string): Slice {
  const paragraphs = text
    .split(/\r?\n/)
    .map((line) => schema.nodes.paragraph!.create(null, line ? schema.text(line) : null));
  return new Slice(Fragment.fromArray(paragraphs), 1, 1);
}

/**
 * The writing assistant: rewrites, shortens, corrects or summarizes the selection (or the
 * document), or answers a request about it.
 */
export function AssistantPane({ view, open, onOpen, onClose, assistant }: AssistantPaneProps) {
  // Where a result goes: the selection when the request was made, or the document's end.
  const target = useRef<{ from: number; to: number }>(undefined);
  if (!view) return null;

  const apply = (result: string, mode: 'replace' | 'below') => {
    if (!target.current) return;
    const { state } = view;
    const end = Math.min(target.current.to, state.doc.content.size);
    const tr =
      mode === 'replace'
        ? state.tr.replaceRange(Math.min(target.current.from, end), end, textSlice(result))
        : state.tr.insert(
            state.doc.resolve(end).depth ? state.doc.resolve(end).after(1) : end,
            textSlice(result).content,
          );
    view.dispatch(
      tr.setSelection(TextSelection.near(tr.doc.resolve(tr.mapping.map(end)))).scrollIntoView(),
    );
    view.focus();
  };

  return (
    <Assistant<AssistantAction>
      open={open}
      onOpen={onOpen}
      onClose={onClose}
      ask={assistant}
      hint="Works on the selection, or the whole document when nothing is selected."
      actions={ACTIONS}
      requestActions={[['custom', 'Ask']]}
      placeholder="Ask anything, e.g. “Turn this into a bulleted list”"
      source={(action) => {
        const { from, to, empty } = view.state.selection;
        const doc = view.state.doc;
        const text = empty
          ? doc.textBetween(0, doc.content.size, '\n', ' ')
          : doc.textBetween(from, to, '\n', ' ');
        if (!text.trim() && action !== 'custom')
          return 'Select some text, or write something first.';
        target.current = empty ? { from: to, to } : { from, to };
        return { text };
      }}
      uses={() => [
        {
          label: view.state.selection.empty ? 'Insert' : 'Replace selection',
          run: (r) => apply(r, 'replace'),
        },
        { label: 'Insert below', run: (r) => apply(r, 'below') },
      ]}
    />
  );
}
