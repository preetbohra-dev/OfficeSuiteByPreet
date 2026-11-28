import { useEffect, useId, useMemo, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import { commandState, useCommandContext } from './commands';
import { Icon } from './icons';
import { paletteResults } from './palette';
import { cx } from './util';

export interface CommandPaletteProps {
  open: boolean;
  onClose(): void;
  /** Text to start with, e.g. what was typed in the title bar search box. */
  initialQuery?: string;
  placeholder?: string;
  limit?: number;
}

/**
 * "Tell me what you want to do": a modal search over every registered command.
 * Arrow keys move, Enter runs, Escape closes. Recently run commands are listed first.
 */
export function CommandPalette({
  open,
  onClose,
  initialQuery = '',
  placeholder = 'Tell me what you want to do',
  limit = 50,
}: CommandPaletteProps) {
  const value = useCommandContext();
  const listId = useId();
  const inputRef = useRef<HTMLInputElement>(null);
  const listRef = useRef<HTMLDivElement>(null);
  const [query, setQuery] = useState(initialQuery);
  const [active, setActive] = useState(0);

  useEffect(() => {
    if (!open) return;
    setQuery(initialQuery);
    setActive(0);
    const previous = document.activeElement as HTMLElement | null;
    inputRef.current?.focus();
    return () => previous?.focus?.();
  }, [open, initialQuery]);

  const results = useMemo(
    () => (open ? paletteResults(value.registry, query, value.recent, limit) : []),
    // `version` refreshes enabled state after commands run.
    [open, value.registry, value.recent, value.version, query, limit],
  );

  useEffect(() => {
    listRef.current
      ?.querySelector<HTMLElement>(`[data-index="${active}"]`)
      ?.scrollIntoView?.({ block: 'nearest' });
  }, [active]);

  if (!open) return null;

  const run = (id: string) => {
    if (!value.registry.isEnabled(id, value.ctx)) return;
    onClose();
    void value.execute(id);
  };
  const recent = new Set(value.recent);

  return createPortal(
    <div
      className="wd-palette-backdrop"
      onMouseDown={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
    >
      <div
        role="dialog"
        aria-modal="true"
        aria-label="Command palette"
        className="wd-palette"
        onKeyDown={(e) => {
          if (e.key === 'Tab') {
            // Only the input is focusable; keep focus there.
            e.preventDefault();
            inputRef.current?.focus();
          }
        }}
      >
        <div className="wd-palette-search">
          <Icon name="search" size={16} />
          <input
            ref={inputRef}
            className="wd-palette-input"
            role="combobox"
            aria-label={placeholder}
            aria-expanded="true"
            aria-controls={listId}
            aria-autocomplete="list"
            aria-activedescendant={results[active] ? `${listId}-${active}` : undefined}
            placeholder={placeholder}
            value={query}
            onChange={(e) => {
              setQuery(e.target.value);
              setActive(0);
            }}
            onKeyDown={(e) => {
              if (e.key === 'ArrowDown') {
                e.preventDefault();
                setActive((a) => Math.min(results.length - 1, a + 1));
              } else if (e.key === 'ArrowUp') {
                e.preventDefault();
                setActive((a) => Math.max(0, a - 1));
              } else if (e.key === 'PageDown') {
                e.preventDefault();
                setActive((a) => Math.min(results.length - 1, a + 8));
              } else if (e.key === 'PageUp') {
                e.preventDefault();
                setActive((a) => Math.max(0, a - 8));
              } else if (e.key === 'Enter') {
                e.preventDefault();
                const command = results[active];
                if (command) run(command.id);
              } else if (e.key === 'Escape') {
                e.preventDefault();
                e.stopPropagation();
                onClose();
              }
            }}
          />
        </div>
        <div
          ref={listRef}
          role="listbox"
          id={listId}
          aria-label="Commands"
          className="wd-palette-list"
        >
          {results.length === 0 && <div className="wd-palette-empty">No matching commands</div>}
          {results.map((command, i) => {
            const state = commandState(value, command.id);
            return (
              <div
                key={command.id}
                id={`${listId}-${i}`}
                data-index={i}
                role="option"
                aria-selected={i === active}
                aria-disabled={!state.enabled || undefined}
                className={cx(
                  'wd-palette-item',
                  i === active && 'is-active',
                  !state.enabled && 'is-disabled',
                )}
                onMouseMove={() => setActive(i)}
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => run(command.id)}
              >
                <span className="wd-palette-label">{state.label}</span>
                {recent.has(command.id) && <span className="wd-palette-badge">Recent</span>}
                {state.checked && <Icon name="check" size={14} />}
                {state.shortcut && <kbd className="wd-palette-shortcut">{state.shortcut}</kbd>}
              </div>
            );
          })}
        </div>
      </div>
    </div>,
    document.body,
  );
}
