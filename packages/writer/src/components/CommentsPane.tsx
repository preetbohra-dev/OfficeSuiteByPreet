import { IconButton } from '@workdeck/ui';
import { TextSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { useEffect, useRef } from 'react';
import { anchoredComments, commentAt, deleteComment, editComment } from '../comments';

export interface CommentsPaneProps {
  view: EditorView | null;
  open: boolean;
  onClose(): void;
  /** Bumped on every editor update so the list stays current. */
  revision: number;
}

function formatDate(iso: string | undefined): string {
  const date = iso ? new Date(iso) : undefined;
  return date && !Number.isNaN(date.getTime())
    ? date.toLocaleString(undefined, { dateStyle: 'medium', timeStyle: 'short' })
    : '';
}

/** The comments down the side of the page, in the order of the text they are about. */
export function CommentsPane({ view, open, onClose, revision }: CommentsPaneProps) {
  void revision;
  const comments = view ? anchoredComments(view.state.doc) : [];
  const active = view ? commentAt(view.state)?.comment.id : undefined;
  const boxes = useRef(new Map<number, HTMLTextAreaElement>());
  const newest = comments.reduce((max, a) => Math.max(max, a.comment.id), -1);
  const seenNewest = useRef<number | null>(null);

  // A comment just added is empty: put the cursor in it so the user can type straight away.
  useEffect(() => {
    if (!view) return;
    const seen = seenNewest.current;
    seenNewest.current = Math.max(newest, seen ?? -1);
    // Comments already in the file are not new.
    if (seen === null || newest <= seen) return;
    const added = comments.find((a) => a.comment.id === newest);
    if (added && !added.comment.text) boxes.current.get(newest)?.focus();
  }, [view, newest, comments]);

  if (!view || !open || !comments.length) return null;

  return (
    <aside className="wd-comments" aria-label="Comments">
      <div className="wd-comments-head">
        <h2>Comments</h2>
        <IconButton icon="close" label="Close comments" onClick={onClose} />
      </div>
      <ol className="wd-comments-list">
        {comments.map(({ comment, from, to }) => (
          <li
            key={comment.id}
            className={`wd-comment-card${comment.id === active ? ' is-active' : ''}`}
            onMouseDown={(e) => {
              if ((e.target as HTMLElement).closest('textarea, button')) return;
              e.preventDefault();
              const { state } = view;
              view.dispatch(
                state.tr.setSelection(TextSelection.create(state.doc, from, to)).scrollIntoView(),
              );
              view.focus();
            }}
          >
            <div className="wd-comment-meta">
              <span className="wd-comment-author">{comment.author || 'Author'}</span>
              <span className="wd-comment-date">{formatDate(comment.date)}</span>
              <IconButton
                icon="close"
                label="Delete comment"
                onClick={() => {
                  deleteComment(comment.id)(view.state, view.dispatch);
                  view.focus();
                }}
              />
            </div>
            <textarea
              ref={(el) => {
                if (el) boxes.current.set(comment.id, el);
                else boxes.current.delete(comment.id);
              }}
              className="wd-input wd-comment-text"
              aria-label={`Comment by ${comment.author || 'Author'}`}
              placeholder="Type your comment"
              rows={Math.min(8, Math.max(2, comment.text.split('\n').length))}
              value={comment.text}
              onChange={(e) => editComment(comment.id, e.target.value)(view.state, view.dispatch)}
              onKeyDown={(e) => {
                if (e.key === 'Escape') {
                  e.preventDefault();
                  view.focus();
                }
              }}
            />
          </li>
        ))}
      </ol>
    </aside>
  );
}
