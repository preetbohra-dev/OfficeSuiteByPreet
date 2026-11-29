import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { noteSummary, type NoteInfo } from '../../shared/notes';

/** How long typing pauses before a note is saved. */
const SAVE_DELAY = 400;

/**
 * Notes: a searchable list of Markdown notes and an editor for the selected one. Changes save
 * by themselves shortly after typing stops, and when switching notes or closing.
 */
export function NotesWindow() {
  const api = window.workdeck;
  const [notes, setNotes] = useState<NoteInfo[]>([]);
  const [selected, setSelected] = useState<string>();
  const [text, setText] = useState('');
  const [query, setQuery] = useState('');
  const [saved, setSaved] = useState(true);
  const pending = useRef<{ id: string | undefined; text: string } | null>(null);
  const timer = useRef<ReturnType<typeof setTimeout>>(undefined);
  const editor = useRef<HTMLTextAreaElement>(null);

  const refresh = useCallback(() => api.listNotes().then(setNotes), [api]);
  useEffect(() => {
    api.setTitle('Notes - Workdeck');
    void refresh();
  }, [api, refresh]);

  /** Writes the pending change now; resolves to the note's id. */
  const flush = useCallback(async () => {
    clearTimeout(timer.current);
    const change = pending.current;
    pending.current = null;
    if (!change) return selected;
    const id = await api.saveNote(change.id, change.text);
    setSaved(true);
    if (!change.id) setSelected(id);
    void refresh();
    return id;
  }, [api, refresh, selected]);

  useEffect(() => {
    const onLeave = () => void flush();
    window.addEventListener('beforeunload', onLeave);
    return () => window.removeEventListener('beforeunload', onLeave);
  }, [flush]);

  const open = async (id: string) => {
    await flush();
    setSelected(id);
    setText(await api.readNote(id));
    setSaved(true);
  };

  const create = async () => {
    await flush();
    const id = await api.saveNote(undefined, '');
    setSelected(id);
    setText('');
    void refresh();
    editor.current?.focus();
  };

  const edit = (value: string) => {
    setText(value);
    setSaved(false);
    pending.current = { id: selected, text: value };
    clearTimeout(timer.current);
    timer.current = setTimeout(() => void flush(), SAVE_DELAY);
  };

  const remove = async () => {
    if (!selected) return;
    clearTimeout(timer.current);
    pending.current = null;
    await api.deleteNote(selected);
    setSelected(undefined);
    setText('');
    void refresh();
  };

  const shown = useMemo(() => {
    const q = query.trim().toLowerCase();
    return q ? notes.filter((n) => `${n.title}\n${n.preview}`.toLowerCase().includes(q)) : notes;
  }, [notes, query]);

  const title = selected ? noteSummary(text).title : undefined;
  return (
    <div className="notes">
      <aside className="notes__list" aria-label="Notes">
        <div className="notes__tools">
          <input
            type="search"
            placeholder="Search notes"
            aria-label="Search notes"
            value={query}
            onChange={(e) => setQuery(e.target.value)}
          />
          <button className="notes__new" onClick={() => void create()}>
            New note
          </button>
        </div>
        {shown.length === 0 ? (
          <p className="notes__empty">
            {query ? 'No notes match your search.' : 'No notes yet. Start one with New note.'}
          </p>
        ) : (
          <ul role="listbox" aria-label="All notes">
            {shown.map((n) => (
              <li
                key={n.id}
                role="option"
                aria-selected={n.id === selected}
                tabIndex={0}
                className={n.id === selected ? 'is-selected' : undefined}
                onClick={() => void open(n.id)}
                onKeyDown={(e) => {
                  if (e.key === 'Enter') void open(n.id);
                }}
              >
                <strong>{n.id === selected ? (title ?? n.title) : n.title}</strong>
                <span>
                  {new Date(n.modified).toLocaleDateString([], { day: 'numeric', month: 'short' })}{' '}
                  {n.preview}
                </span>
              </li>
            ))}
          </ul>
        )}
      </aside>
      <main className="notes__editor">
        {selected ? (
          <>
            <div className="notes__bar">
              <span aria-live="polite">{saved ? 'Saved' : 'Saving…'}</span>
              <button onClick={() => void remove()}>Delete note</button>
            </div>
            <textarea
              ref={editor}
              aria-label="Note"
              value={text}
              placeholder="Title on the first line, then anything you like. Markdown works."
              onChange={(e) => edit(e.target.value)}
              onBlur={() => void flush()}
              spellCheck
            />
          </>
        ) : (
          <p className="notes__empty">Pick a note, or start a new one.</p>
        )}
      </main>
    </div>
  );
}
