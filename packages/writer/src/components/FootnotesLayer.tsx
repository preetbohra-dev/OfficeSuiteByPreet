import type { EditorView } from 'prosemirror-view';
import { useEffect, useRef } from 'react';
import { footnotesOf, setFootnoteText } from '../footnotes';

export interface FootnotesLayerProps {
  view: EditorView | null;
  /** Bumped on every editor update. */
  revision: number;
  /** The 1-based page a document position is on. */
  pageOf(pos: number): number;
  /** Page geometry in CSS px. */
  pitch: number;
  pageHeight: number;
  marginLeft: number;
  marginRight: number;
  marginBottom: number;
  /** Position of a footnote to put the cursor in (one just inserted), once. */
  focus: number | null;
  onFocused(): void;
}

/**
 * Footnote text at the bottom of the page holding each reference, in the space the layout
 * engine keeps free for it. Edited in place; deleting the reference deletes the note.
 */
export function FootnotesLayer(props: FootnotesLayerProps) {
  const { view, pageOf, pitch, pageHeight, focus, onFocused } = props;
  void props.revision;
  const boxes = useRef(new Map<number, HTMLTextAreaElement>());
  const notes = view ? footnotesOf(view.state.doc) : [];

  useEffect(() => {
    if (focus === null) return;
    boxes.current.get(focus)?.focus();
    onFocused();
  }, [focus, onFocused]);

  if (!view || !notes.length) return null;
  const byPage = new Map<number, typeof notes>();
  for (const note of notes) {
    const page = pageOf(note.pos);
    byPage.set(page, [...(byPage.get(page) ?? []), note]);
  }

  return (
    <div className="wd-writer-notes">
      {[...byPage].map(([page, onPage]) => (
        <div
          key={page}
          className="wd-footnotes"
          role="group"
          aria-label={`Footnotes on page ${page}`}
          style={{
            left: props.marginLeft,
            right: props.marginRight,
            bottom: `calc(100% - ${(page - 1) * pitch + pageHeight - props.marginBottom}px)`,
          }}
        >
          {onPage.map((note) => (
            <label key={note.pos} className="wd-footnote">
              <sup>{note.number}</sup>
              <textarea
                ref={(el) => {
                  if (el) boxes.current.set(note.pos, el);
                  else boxes.current.delete(note.pos);
                }}
                aria-label={`Footnote ${note.number}`}
                rows={1}
                value={note.text}
                onChange={(e) =>
                  setFootnoteText(note.pos, e.target.value)(view.state, view.dispatch)
                }
                onKeyDown={(e) => {
                  if (e.key === 'Escape') {
                    e.preventDefault();
                    view.focus();
                  }
                }}
              />
            </label>
          ))}
        </div>
      ))}
    </div>
  );
}
