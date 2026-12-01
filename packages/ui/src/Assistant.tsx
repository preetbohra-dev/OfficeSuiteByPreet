import { useState } from 'react';
import { Icon } from './icons';
import { Button, IconButton } from './primitives/Button';

export interface AssistantRequest<A extends string> {
  action: A;
  /** The text (or formula) the request is about. */
  text: string;
  /** What the user typed. */
  instruction?: string;
}

export interface AssistantUse {
  label: string;
  run(result: string): void;
}

export interface AssistantProps<A extends string> {
  open: boolean;
  onOpen(): void;
  onClose(): void;
  ask(request: AssistantRequest<A>): Promise<string>;
  hint: string;
  /** One-click requests about the source text. */
  actions: [A, string][];
  /** Requests that send what the user typed, e.g. [['custom', 'Ask']]. */
  requestActions: [A, string][];
  placeholder: string;
  /** The text a request is about, read when the user asks; a string is a message to show instead. */
  source(action: A): { text: string } | string;
  /** Ways to use a result; Discard is always offered. */
  uses(action: A): AssistantUse[];
}

/** The remote error without Electron's IPC wrapper. */
function message(e: unknown): string {
  return e instanceof Error
    ? e.message.replace(/^Error invoking remote method '[^']+': (Error: )?/, '')
    : String(e);
}

/**
 * The AI assistant: a floating button that opens a side pane. Results are shown first and
 * only change the document when the user picks one of `uses`.
 */
export function Assistant<A extends string>(props: AssistantProps<A>) {
  const { open, onOpen, onClose, ask, actions, requestActions } = props;
  const [request, setRequest] = useState('');
  const [result, setResult] = useState<{ action: A; text: string }>();
  const [error, setError] = useState<string>();
  const [busy, setBusy] = useState(false);

  if (!open) {
    return (
      <button
        type="button"
        className="wd-assistant-fab"
        aria-label="Ask the assistant"
        title="Ask the assistant"
        onClick={onOpen}
      >
        <Icon name="sparkle" size={22} />
      </button>
    );
  }

  const run = async (action: A, instruction?: string) => {
    const source = props.source(action);
    setResult(undefined);
    if (typeof source === 'string') {
      setError(source);
      return;
    }
    setBusy(true);
    setError(undefined);
    try {
      setResult({ action, text: await ask({ action, text: source.text, instruction }) });
    } catch (e) {
      setError(message(e));
    } finally {
      setBusy(false);
    }
  };

  return (
    <aside className="wd-assistant" aria-label="Assistant">
      <div className="wd-assistant-head">
        <h2>Assistant</h2>
        <IconButton icon="close" label="Close assistant" onClick={onClose} />
      </div>
      <p className="wd-assistant-hint">{props.hint}</p>
      <div className="wd-assistant-actions">
        {actions.map(([action, label]) => (
          <Button key={action} disabled={busy} onClick={() => void run(action)}>
            {label}
          </Button>
        ))}
      </div>
      <textarea
        className="wd-assistant-request"
        aria-label="Ask the assistant"
        placeholder={props.placeholder}
        value={request}
        onChange={(e) => setRequest(e.target.value)}
      />
      <div className="wd-assistant-actions">
        {requestActions.map(([action, label], i) => (
          <Button
            key={action}
            variant={i === 0 ? 'primary' : 'default'}
            disabled={busy || !request.trim()}
            onClick={() => void run(action, request.trim())}
          >
            {label}
          </Button>
        ))}
      </div>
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
      {result && (
        <section className="wd-assistant-result" aria-label="Assistant result">
          <div className="wd-assistant-text">{result.text}</div>
          <div className="wd-assistant-actions">
            {props.uses(result.action).map((use, i) => (
              <Button
                key={use.label}
                variant={i === 0 ? 'primary' : 'default'}
                onClick={() => {
                  use.run(result.text);
                  setResult(undefined);
                }}
              >
                {use.label}
              </Button>
            ))}
            <Button onClick={() => setResult(undefined)}>Discard</Button>
          </div>
        </section>
      )}
    </aside>
  );
}
