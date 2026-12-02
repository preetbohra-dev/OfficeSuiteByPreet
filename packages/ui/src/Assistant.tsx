import { Fragment, useEffect, useRef, useState, type FormEvent } from 'react';
import { Icon } from './icons';
import { Button, IconButton } from './primitives/Button';

export interface AssistantMessage {
  role: 'user' | 'assistant';
  content: string;
}

/** One chat turn as an editor sends it: its document, read fresh, and the conversation. */
export interface AssistantRequest {
  context: string;
  messages: AssistantMessage[];
}

export interface AssistantUse {
  label: string;
  /** Uses the reply; may resolve to a note to show under it, such as an error. */
  run(): void | string | undefined | Promise<void | string | undefined>;
}

export interface AssistantProps {
  open: boolean;
  onOpen(): void;
  onClose(): void;
  /** Sends the conversation, ending with the user's new message, with the document. */
  ask(messages: AssistantMessage[]): Promise<string>;
  hint: string;
  placeholder: string;
  /** Messages offered as one-click starters while the chat is empty. */
  suggestions: string[];
  /** Ways to use an assistant reply in the document. */
  uses(reply: string): AssistantUse[];
}

/** The text of the first ```lang fenced block in a reply. */
export function fencedBlock(reply: string, lang: string): string | undefined {
  const fence = new RegExp('```' + lang + '[ \\t]*\\r?\\n([\\s\\S]*?)\\r?\\n?```');
  return fence.exec(reply)?.[1];
}

/** The remote error without Electron's IPC wrapper. */
function message(e: unknown): string {
  return e instanceof Error
    ? e.message.replace(/^Error invoking remote method '[^']+': (Error: )?/, '')
    : String(e);
}

/** A reply with its fenced blocks shown as code. */
function Reply({ text }: { text: string }) {
  return (
    <>
      {text.split('```').map((part, i) =>
        i % 2 ? (
          <pre key={i} className="wd-assistant-code">
            {part.replace(/^[^\n]*\n/, '')}
          </pre>
        ) : (
          <Fragment key={i}>{part.trim()}</Fragment>
        ),
      )}
    </>
  );
}

/**
 * The AI assistant: a floating button that opens a chat beside the document. Each turn sends
 * the whole conversation with the document as it is now, so the user can build on earlier
 * replies. Replies only change the document when the user picks one of `uses`.
 */
export function Assistant(props: AssistantProps) {
  const { open, onOpen, onClose, ask } = props;
  const [messages, setMessages] = useState<AssistantMessage[]>([]);
  const [notes, setNotes] = useState<Record<number, string>>({});
  const [draft, setDraft] = useState('');
  const [error, setError] = useState<string>();
  const [busy, setBusy] = useState(false);
  const log = useRef<HTMLDivElement>(null);

  useEffect(() => {
    if (log.current) log.current.scrollTop = log.current.scrollHeight;
  }, [messages, busy, notes]);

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

  const send = async (text: string) => {
    if (!text.trim() || busy) return;
    const next: AssistantMessage[] = [...messages, { role: 'user', content: text.trim() }];
    setMessages(next);
    setDraft('');
    setError(undefined);
    setBusy(true);
    try {
      const reply = await ask(next);
      setMessages([...next, { role: 'assistant', content: reply }]);
    } catch (e) {
      // The failed message comes back to the box, so the chat never has two questions in a row.
      setMessages(messages);
      setDraft(text);
      setError(message(e));
    } finally {
      setBusy(false);
    }
  };

  const submit = (e: FormEvent) => {
    e.preventDefault();
    void send(draft);
  };

  return (
    <aside className="wd-assistant" aria-label="Assistant">
      <div className="wd-assistant-head">
        <h2>Assistant</h2>
        <div>
          <Button
            variant="subtle"
            disabled={busy || !messages.length}
            onClick={() => {
              setMessages([]);
              setNotes({});
              setError(undefined);
            }}
          >
            New chat
          </Button>
          <IconButton icon="close" label="Close assistant" onClick={onClose} />
        </div>
      </div>
      <div className="wd-assistant-log" role="log" aria-label="Conversation" ref={log}>
        {!messages.length && (
          <>
            <p className="wd-assistant-hint">{props.hint}</p>
            <div className="wd-assistant-actions">
              {props.suggestions.map((s) => (
                <Button key={s} disabled={busy} onClick={() => void send(s)}>
                  {s}
                </Button>
              ))}
            </div>
          </>
        )}
        {messages.map((m, i) =>
          m.role === 'user' ? (
            <div key={i} className="wd-assistant-msg is-user">
              {m.content}
            </div>
          ) : (
            <section key={i} className="wd-assistant-msg is-assistant" aria-label="Assistant reply">
              <Reply text={m.content} />
              {props.uses(m.content).length > 0 && (
                <div className="wd-assistant-actions">
                  {props.uses(m.content).map((use) => (
                    <Button
                      key={use.label}
                      onClick={() =>
                        void Promise.resolve(use.run()).then((note) =>
                          setNotes((n) => ({ ...n, [i]: note || `${use.label}: done.` })),
                        )
                      }
                    >
                      {use.label}
                    </Button>
                  ))}
                </div>
              )}
              {notes[i] && <p className="wd-assistant-hint">{notes[i]}</p>}
            </section>
          ),
        )}
        {busy && (
          <p className="wd-assistant-status" role="status">
            Thinking…
          </p>
        )}
        {error && (
          <p className="wd-assistant-error" role="alert">
            {error}
          </p>
        )}
      </div>
      <form className="wd-assistant-form" onSubmit={submit}>
        <textarea
          className="wd-assistant-request"
          aria-label="Message the assistant"
          placeholder={props.placeholder}
          value={draft}
          onChange={(e) => setDraft(e.target.value)}
          onKeyDown={(e) => {
            if (e.key === 'Enter' && !e.shiftKey && !e.nativeEvent.isComposing) submit(e);
          }}
        />
        <Button type="submit" variant="primary" disabled={busy || !draft.trim()}>
          Send
        </Button>
      </form>
    </aside>
  );
}
