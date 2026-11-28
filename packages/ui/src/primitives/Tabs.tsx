import { useId, useRef, type KeyboardEvent, type ReactNode } from 'react';
import { cx } from '../util';

export interface TabDef {
  id: string;
  label: string;
  content: ReactNode;
  disabled?: boolean;
}

export interface TabsProps {
  tabs: TabDef[];
  selected: string;
  onSelect(id: string): void;
  'aria-label'?: string;
  orientation?: 'horizontal' | 'vertical';
  className?: string;
}

/** WAI-ARIA tabs with roving focus (arrows, Home, End) and automatic activation. */
export function Tabs({
  tabs,
  selected,
  onSelect,
  'aria-label': ariaLabel,
  orientation = 'horizontal',
  className,
}: TabsProps) {
  const base = useId();
  const listRef = useRef<HTMLDivElement>(null);
  const enabled = tabs.filter((t) => !t.disabled);
  const current = tabs.find((t) => t.id === selected) ?? enabled[0];

  const onKeyDown = (event: KeyboardEvent) => {
    const next = orientation === 'horizontal' ? 'ArrowRight' : 'ArrowDown';
    const prev = orientation === 'horizontal' ? 'ArrowLeft' : 'ArrowUp';
    const index = enabled.findIndex((t) => t.id === current?.id);
    let target: TabDef | undefined;
    if (event.key === next) target = enabled[(index + 1) % enabled.length];
    else if (event.key === prev) target = enabled[(index - 1 + enabled.length) % enabled.length];
    else if (event.key === 'Home') target = enabled[0];
    else if (event.key === 'End') target = enabled.at(-1);
    if (!target) return;
    event.preventDefault();
    onSelect(target.id);
    const id = target.id;
    const tabEls = listRef.current?.querySelectorAll<HTMLElement>('[role="tab"]') ?? [];
    [...tabEls].find((el) => el.dataset.tabId === id)?.focus();
  };

  return (
    <div className={cx('wd-tabs', `wd-tabs--${orientation}`, className)}>
      <div
        ref={listRef}
        role="tablist"
        aria-label={ariaLabel}
        aria-orientation={orientation}
        className="wd-tabs-list"
        onKeyDown={onKeyDown}
      >
        {tabs.map((tab) => {
          const isSelected = tab.id === current?.id;
          return (
            <button
              key={tab.id}
              type="button"
              role="tab"
              id={`${base}-tab-${tab.id}`}
              data-tab-id={tab.id}
              aria-selected={isSelected}
              aria-controls={`${base}-panel-${tab.id}`}
              tabIndex={isSelected ? 0 : -1}
              disabled={tab.disabled}
              className={cx('wd-tab', isSelected && 'is-selected')}
              onClick={() => onSelect(tab.id)}
            >
              {tab.label}
            </button>
          );
        })}
      </div>
      {current && (
        <div
          role="tabpanel"
          id={`${base}-panel-${current.id}`}
          aria-labelledby={`${base}-tab-${current.id}`}
          className="wd-tabs-panel"
          tabIndex={0}
        >
          {current.content}
        </div>
      )}
    </div>
  );
}
