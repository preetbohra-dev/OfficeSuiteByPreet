import { Button, Checkbox, IconButton } from '@workdeck/ui';
import type { Command } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { useEffect, useRef, useState } from 'react';
import { findNext, findState, replaceAll, replaceNext, setFindQuery } from '../find';

export interface FindPanelProps {
  view: EditorView | null;
  mode: 'find' | 'replace';
  onModeChange(mode: 'find' | 'replace'): void;
  onClose(): void;
  /** Bumped on every editor update so the match count stays current. */
  revision: number;
}

/** Non-modal Find and Replace panel; matches are highlighted in the document. */
export function FindPanel({ view, mode, onModeChange, onClose, revision }: FindPanelProps) {
  const [query, setQuery] = useState(() => {
    const sel = view?.state.selection;
    return sel && !sel.empty ? view.state.doc.textBetween(sel.from, sel.to).slice(0, 200) : '';
  });
  const [replacement, setReplacement] = useState('');
  const [caseSensitive, setCaseSensitive] = useState(false);
  const [wholeWord, setWholeWord] = useState(false);
  const [message, setMessage] = useState('');
  const input = useRef<HTMLInputElement>(null);

  useEffect(() => {
    input.current?.focus();
    input.current?.select();
  }, [mode]);

  useEffect(() => {
    if (!view) return;
    view.dispatch(setFindQuery(view.state.tr, query, { caseSensitive, wholeWord }));
    setMessage('');
  }, [view, query, caseSensitive, wholeWord]);

  // Clear highlights when the panel closes.
  useEffect(
    () => () => {
      if (view && !view.isDestroyed) view.dispatch(setFindQuery(view.state.tr, '', {}));
    },
    [view],
  );

  void revision;
  const find = view ? findState(view.state) : undefined;
  const count = find?.matches.length ?? 0;
  const current = find && find.current >= 0 ? find.current + 1 : 0;
  const exec = (command: Command) => (view ? command(view.state, view.dispatch) : false);

  return (
    <div
      className="wd-find"
      role="search"
      aria-label={mode === 'find' ? 'Find' : 'Find and Replace'}
      onKeyDown={(e) => {
        if (e.key === 'Escape') {
          e.preventDefault();
          onClose();
          view?.focus();
        }
      }}
    >
      <div className="wd-find-row">
        <input
          ref={input}
          className="wd-input wd-find-input"
          aria-label="Find what"
          placeholder="Find in document"
          value={query}
          onChange={(e) => setQuery(e.target.value)}
          onKeyDown={(e) => {
            if (e.key === 'Enter') {
              e.preventDefault();
              exec(findNext(e.shiftKey ? -1 : 1));
            }
          }}
        />
        <span className="wd-find-count" aria-live="polite">
          {query ? (count ? `${current || '–'} of ${count}` : 'No results') : ''}
        </span>
        <IconButton label="Previous result" icon="chevronUp" onClick={() => exec(findNext(-1))} />
        <IconButton label="Next result" icon="chevronDown" onClick={() => exec(findNext(1))} />
        <IconButton
          label={mode === 'find' ? 'Show replace' : 'Hide replace'}
          icon="replace"
          onClick={() => onModeChange(mode === 'find' ? 'replace' : 'find')}
        />
        <IconButton label="Close" icon="close" onClick={onClose} />
      </div>
      {mode === 'replace' && (
        <div className="wd-find-row">
          <input
            className="wd-input wd-find-input"
            aria-label="Replace with"
            placeholder="Replace with"
            value={replacement}
            onChange={(e) => setReplacement(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Enter') {
                e.preventDefault();
                exec(replaceNext(replacement));
              }
            }}
          />
          <Button onClick={() => exec(replaceNext(replacement))} disabled={!count}>
            Replace
          </Button>
          <Button
            onClick={() =>
              exec(replaceAll(replacement, (n) => setMessage(`Replaced ${n} occurrence(s).`)))
            }
            disabled={!count}
          >
            Replace All
          </Button>
        </div>
      )}
      <div className="wd-find-row wd-find-options">
        <Checkbox label="Match case" checked={caseSensitive} onChange={setCaseSensitive} />
        <Checkbox label="Whole words" checked={wholeWord} onChange={setWholeWord} />
        {message && <span role="status">{message}</span>}
      </div>
    </div>
  );
}
