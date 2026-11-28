import type { ReactNode } from 'react';
import { Icon } from './icons';
import { cx } from './util';

export interface TitleBarProps {
  /** e.g. "Quarterly report.docx". */
  documentName: string;
  /** e.g. "Workdeck Writer". */
  appName: string;
  /** Marks unsaved changes. */
  dirty?: boolean;
  /** Left of the title: app icon, Quick Access Toolbar. */
  start?: ReactNode;
  /** Right edge: account, window controls drawn by the desktop shell. */
  end?: ReactNode;
  /** Opens the command palette; the search box is hidden without it. */
  onOpenSearch?(): void;
  searchPlaceholder?: string;
  className?: string;
}

/**
 * Title bar layout: [start] [document — app] [search] [end]. The bar is a window drag
 * region (`-webkit-app-region: drag`) and its interactive children opt out.
 */
export function TitleBar({
  documentName,
  appName,
  dirty,
  start,
  end,
  onOpenSearch,
  searchPlaceholder = 'Tell me what you want to do',
  className,
}: TitleBarProps) {
  return (
    <header className={cx('wd-titlebar', className)}>
      <div className="wd-titlebar-start">{start}</div>
      <div className="wd-titlebar-title" title={`${documentName} - ${appName}`}>
        <span className="wd-titlebar-doc">
          {documentName}
          {dirty && <span aria-label="unsaved changes"> •</span>}
        </span>
        <span className="wd-titlebar-sep" aria-hidden="true">
          {' – '}
        </span>
        <span className="wd-titlebar-app">{appName}</span>
      </div>
      {onOpenSearch && (
        <button
          type="button"
          className="wd-titlebar-search"
          aria-label={searchPlaceholder}
          aria-keyshortcuts="Alt+Q"
          onClick={onOpenSearch}
        >
          <Icon name="search" size={14} />
          <span>{searchPlaceholder}</span>
          <kbd className="wd-titlebar-kbd">Alt+Q</kbd>
        </button>
      )}
      <div className="wd-titlebar-end">{end}</div>
    </header>
  );
}
