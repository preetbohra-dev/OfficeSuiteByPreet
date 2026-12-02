import { Assistant, fencedBlock } from '@workdeck/ui';
import { Fragment, Slice } from 'prosemirror-model';
import { TextSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import type { EditorHost } from '../host';
import { schema } from '../schema';

export interface AssistantPaneProps {
  view: EditorView | null;
  open: boolean;
  onOpen(): void;
  onClose(): void;
  assistant: NonNullable<EditorHost['assistant']>;
}

/** Paragraphs of plain text as a slice, so line breaks become paragraphs. */
function textSlice(text: string): Slice {
  const paragraphs = text
    .split(/\r?\n/)
    .map((line) => schema.nodes.paragraph!.create(null, line ? schema.text(line) : null));
  return new Slice(Fragment.fromArray(paragraphs), 1, 1);
}

/** The document for the assistant: its text, and the selection "this" refers to. */
export function writerContext(view: EditorView): string {
  const { doc, selection } = view.state;
  const all = doc.textBetween(0, doc.content.size, '\n', ' ');
  const selected = doc.textBetween(selection.from, selection.to, '\n', ' ');
  return selected.trim()
    ? `Selected text (what "this" or "the selection" means):\n${selected}\n\nWhole document:\n${all}`
    : `Nothing is selected; the cursor is in the document.\n\nWhole document:\n${all}`;
}

/** The writing assistant: a chat about the document that can write into it. */
export function AssistantPane({ view, open, onOpen, onClose, assistant }: AssistantPaneProps) {
  if (!view) return null;

  /** Puts text at the selection (replacing it), or after the paragraph the cursor is in. */
  const apply = (text: string, mode: 'replace' | 'below') => {
    const { state } = view;
    const { from, to } = state.selection;
    const tr =
      mode === 'replace'
        ? state.tr.replaceRange(from, to, textSlice(text))
        : state.tr.insert(
            state.doc.resolve(to).depth ? state.doc.resolve(to).after(1) : to,
            textSlice(text).content,
          );
    view.dispatch(
      tr.setSelection(TextSelection.near(tr.doc.resolve(tr.mapping.map(to)))).scrollIntoView(),
    );
    view.focus();
  };

  return (
    <Assistant
      open={open}
      onOpen={onOpen}
      onClose={onClose}
      ask={(messages) => assistant({ context: writerContext(view), messages })}
      hint="Ask about the document, or ask for writing. Select text first to work on just that part."
      placeholder="Message the assistant, e.g. “Make the selection friendlier”"
      suggestions={[
        'Improve the writing of the selection',
        'Fix spelling and grammar in the selection',
        'Summarize the document',
      ]}
      uses={(reply) => {
        const text = fencedBlock(reply, 'text');
        if (text === undefined) return [];
        return [
          {
            label: view.state.selection.empty ? 'Insert' : 'Replace selection',
            run: () => apply(text, 'replace'),
          },
          { label: 'Insert below', run: () => apply(text, 'below') },
        ];
      }}
    />
  );
}
