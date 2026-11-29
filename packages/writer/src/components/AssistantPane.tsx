import { Button, IconButton } from '@workdeck/ui';
import { Fragment, Slice } from 'prosemirror-model';
import { TextSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { useState } from 'react';
import type { AssistantAction, EditorHost } from '../host';
import { schema } from '../schema';

export interface AssistantPaneProps {
  view: EditorView | null;
  open: boolean;
  onClose(): void;
  assistant: NonNullable<EditorHost['assistant']>;
}

const ACTIONS: [AssistantAction, string][] = [
  ['improve', 'Improve writing'],
  ['shorter', 'Make shorter'],
  ['fix', 'Fix spelling & grammar'],
  ['summarize', 'Summarize'],
];

/** Plain text of the selection, or of the whole document when nothing is selected. */
function sourceText(view: EditorView): { text: string; whole: boolean } {
  const { from, to, empty } = view.state.selection;
  const doc = view.state.doc;
  return empty
    ? { text: doc.textBetween(0, doc.content.size, '\n', ' '), whole: true }
    : { text: doc.textBetween(from, to, '\n', ' '), whole: false };
}

/** Paragraphs of plain text as a slice, so line breaks become paragraphs. */
function textSlice(text: string): Slice {
  const paragraphs = text
    .split(/\r?\n/)
    .map((line) => schema.nodes.paragraph!.create(null, line ? schema.text(line) : null));
  return new Slice(Fragment.fromArray(paragraphs), 1, 1);
}

/**
 * The writing assistant: rewrites, shortens, corrects or summarizes the selection (or the
 * document), or answers a request about it. Results are shown first and only change the
 * document when the user chooses Replace or Insert.
 */
export function AssistantPane({ view, open, onClose, assistant }: AssistantPaneProps) {
  const [request, setRequest] = useState('');
  const [result, setResult] = useState<string>();
  const [error, setError] = useState<string>();
  const [busy, setBusy] = useState(false);
  const [target, setTarget] = useState<{ from: number; to: number }>();

  if (!view || !open) return null;

  const ask = async (action: AssistantAction) => {
    const { text, whole } = sourceText(view);
    if (!text.trim() && action !== 'custom') {
      setError('Select some text, or write something first.');
      return;
    }
    const { from, to } = view.state.selection;
    setTarget(whole ? { from: to, to } : { from, to });
    setBusy(true);
    setError(undefined);
    setResult(undefined);
    try {
      setResult(
        await assistant({ action, text, instruction: action === 'custom' ? request : undefined }),
      );
    } catch (e) {
      setError(
        e instanceof Error
          ? e.message.replace(/^Error invoking remote method '[^']+': (Error: )?/, '')
          : String(e),
      );
    } finally {
      setBusy(false);
    }
  };

  const apply = (mode: 'replace' | 'below') => {
    if (!result || !target) return;
    const { state } = view;
    const end = Math.min(target.to, state.doc.content.size);
    const tr =
      mode === 'replace'
        ? state.tr.replaceRange(Math.min(target.from, end), end, textSlice(result))
        : state.tr.insert(
            state.doc.resolve(end).depth ? state.doc.resolve(end).after(1) : end,
            textSlice(result).content,
          );
    view.dispatch(
      tr.setSelection(TextSelection.near(tr.doc.resolve(tr.mapping.map(end)))).scrollIntoView(),
    );
    setResult(undefined);
    view.focus();
  };

  return (
    <aside className="wd-assistant" aria-label="Assistant">
      <div className="wd-comments-head">
        <h2>Assistant</h2>
        <IconButton icon="close" label="Close assistant" onClick={onClose} />
      </div>
      <p className="wd-assistant-hint">
        Works on the selection, or the whole document when nothing is selected.
      </p>
      <div className="wd-assistant-actions">
        {ACTIONS.map(([action, label]) => (
          <Button key={action} disabled={busy} onClick={() => void ask(action)}>
            {label}
          </Button>
        ))}
      </div>
      <textarea
        className="wd-assistant-request"
        aria-label="Ask the assistant"
        placeholder="Ask anything, e.g. “Turn this into a bulleted list”"
        value={request}
        onChange={(e) => setRequest(e.target.value)}
      />
      <Button
        variant="primary"
        disabled={busy || !request.trim()}
        onClick={() => void ask('custom')}
      >
        Ask
      </Button>
      {busy && (
        <p className="wd-assistant-status" role="status">
          Working…
        </p>
      )}
      {error && (
        <p className="wd-assistant-error" role="alert">
          {error}
        </p>
      )}
      {result !== undefined && (
        <section className="wd-assistant-result" aria-label="Assistant result">
          <div className="wd-assistant-text">{result}</div>
          <div className="wd-assistant-actions">
            <Button variant="primary" onClick={() => apply('replace')}>
              {view.state.selection.empty ? 'Insert' : 'Replace selection'}
            </Button>
            <Button onClick={() => apply('below')}>Insert below</Button>
            <Button onClick={() => setResult(undefined)}>Discard</Button>
          </div>
        </section>
      )}
    </aside>
  );
}
