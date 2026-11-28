import { useEffect, useRef, type ReactNode } from 'react';
import { Icon, renderIcon, type IconSource } from './icons';
import { cx } from './util';

export interface BackstagePage {
  id: string;
  label: string;
  icon?: IconSource;
  /** Content shown on the right. Pages without content are actions (Save, Close). */
  content?: ReactNode;
  /** For action entries: runs instead of switching page. */
  onSelect?(): void;
  /** Draws a divider above this entry (e.g. before Options). */
  separatorBefore?: boolean;
  disabled?: boolean;
}

/** Office's File view order. Apps fill content/onSelect and may drop entries. */
export const BACKSTAGE_PAGE_ORDER = [
  'home',
  'new',
  'open',
  'info',
  'save',
  'saveAs',
  'print',
  'export',
  'close',
  'options',
] as const;

export const BACKSTAGE_DEFAULTS: Record<
  (typeof BACKSTAGE_PAGE_ORDER)[number],
  { label: string; icon: IconSource }
> = {
  home: { label: 'Home', icon: 'home' },
  new: { label: 'New', icon: 'newDocument' },
  open: { label: 'Open', icon: 'folderOpen' },
  info: { label: 'Info', icon: 'info' },
  save: { label: 'Save', icon: 'save' },
  saveAs: { label: 'Save As', icon: 'save' },
  print: { label: 'Print', icon: 'print' },
  export: { label: 'Export', icon: 'export' },
  close: { label: 'Close', icon: 'close' },
  options: { label: 'Options', icon: 'settings' },
};

export interface BackstageProps {
  open: boolean;
  pages: BackstagePage[];
  selected: string;
  onSelect(id: string): void;
  /** Escape or the back arrow: return to the document. */
  onClose(): void;
  /** Heading above the nav, e.g. the app name. */
  title?: string;
  className?: string;
}

/** Full-window File view with a left navigation column and a content area. */
export function Backstage({
  open,
  pages,
  selected,
  onSelect,
  onClose,
  title,
  className,
}: BackstageProps) {
  const backRef = useRef<HTMLButtonElement>(null);

  useEffect(() => {
    if (!open) return;
    const previous = document.activeElement as HTMLElement | null;
    backRef.current?.focus();
    return () => previous?.focus?.();
  }, [open]);

  if (!open) return null;
  const current = pages.find((p) => p.id === selected && p.content !== undefined);

  return (
    <div
      className={cx('wd-backstage', className)}
      role="dialog"
      aria-modal="true"
      aria-label={title ?? 'File'}
      onKeyDown={(event) => {
        if (event.key === 'Escape' && !event.defaultPrevented) {
          event.preventDefault();
          event.stopPropagation();
          onClose();
        }
      }}
    >
      <nav className="wd-backstage-nav" aria-label="File">
        <button
          ref={backRef}
          type="button"
          className="wd-backstage-back"
          aria-label="Back to document"
          title="Back (Esc)"
          onClick={onClose}
        >
          <Icon name="back" size={20} />
        </button>
        {title && <div className="wd-backstage-title">{title}</div>}
        <ul className="wd-backstage-list">
          {pages.map((page) => {
            const isPage = page.content !== undefined;
            const isSelected = isPage && page.id === current?.id;
            return (
              <li key={page.id} className={cx(page.separatorBefore && 'has-separator')}>
                <button
                  type="button"
                  className={cx('wd-backstage-item', isSelected && 'is-selected')}
                  aria-current={isSelected ? 'page' : undefined}
                  disabled={page.disabled}
                  onClick={() => {
                    if (page.onSelect) page.onSelect();
                    if (isPage) onSelect(page.id);
                  }}
                >
                  {renderIcon(page.icon, 18)}
                  <span>{page.label}</span>
                </button>
              </li>
            );
          })}
        </ul>
      </nav>
      <main className="wd-backstage-content">
        {current && (
          <>
            <h1 className="wd-backstage-heading">{current.label}</h1>
            {current.content}
          </>
        )}
      </main>
    </div>
  );
}
