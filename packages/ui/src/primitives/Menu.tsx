import {
  useEffect,
  useRef,
  useState,
  type KeyboardEvent,
  type ReactNode,
  type RefObject,
} from 'react';
import { useCommand } from '../commands';
import { Icon, renderIcon, type IconSource } from '../icons';
import { cx } from '../util';
import { Popover, type CloseReason, type PopoverPlacement } from './Popover';

export interface MenuActionDef {
  type?: 'item';
  id: string;
  /** Falls back to the command's label. */
  label?: string;
  icon?: IconSource;
  /** Registry command: supplies label, enabled, checked and shortcut, and runs on select. */
  command?: string;
  /** Display shortcut when there is no command. */
  shortcut?: string;
  checked?: boolean;
  disabled?: boolean;
  description?: string;
  onSelect?(): void;
  /** Submenu. */
  items?: MenuItemDef[];
}

export type MenuItemDef =
  | MenuActionDef
  | { type: 'separator'; id?: string }
  | { type: 'header'; id?: string; label: string }
  | { type: 'custom'; id: string; render(close: () => void): ReactNode };

export interface MenuProps {
  items: MenuItemDef[];
  anchor: HTMLElement | null;
  open: boolean;
  onClose(reason: CloseReason): void;
  placement?: PopoverPlacement;
  'aria-label'?: string;
  /** Internal: nested menus render in place and close back to their parent item. */
  portal?: boolean;
  /** Focus the first item on open (default) — set false when opened by mouse hover. */
  autoFocus?: boolean;
  className?: string;
}

function isAction(item: MenuItemDef): item is MenuActionDef {
  return item.type === undefined || item.type === 'item';
}

/** Keyboard-navigable menu (role="menu") with checkmarks, shortcuts and submenus. */
export function Menu({
  items,
  anchor,
  open,
  onClose,
  placement = 'bottom-start',
  'aria-label': ariaLabel,
  portal = true,
  autoFocus = true,
  className,
}: MenuProps) {
  const listRef = useRef<HTMLDivElement>(null);
  const [submenu, setSubmenu] = useState<string | null>(null);

  useEffect(() => {
    if (!open) setSubmenu(null);
    else if (autoFocus) {
      focusItem(listRef, 0);
    }
  }, [open, autoFocus]);

  const onKeyDown = (event: KeyboardEvent<HTMLDivElement>) => {
    const target = event.target as HTMLElement;
    // Only handle keys for items of this menu level, not nested submenus.
    if (target.closest('[role="menu"]') !== listRef.current) return;
    const rows = menuRows(listRef);
    const index = rows.indexOf(target);
    switch (event.key) {
      case 'ArrowDown':
        event.preventDefault();
        focusItem(listRef, index + 1);
        break;
      case 'ArrowUp':
        event.preventDefault();
        focusItem(listRef, index < 0 ? rows.length - 1 : index - 1);
        break;
      case 'Home':
        event.preventDefault();
        focusItem(listRef, 0);
        break;
      case 'End':
        event.preventDefault();
        focusItem(listRef, rows.length - 1);
        break;
      case 'ArrowLeft':
        if (!portal) {
          event.preventDefault();
          event.stopPropagation();
          onClose('escape');
          anchor?.focus();
        }
        break;
      case 'Tab':
        onClose('outside');
        break;
    }
  };

  return (
    <Popover
      anchor={anchor}
      open={open}
      onClose={onClose}
      placement={placement}
      portal={portal}
      className={cx('wd-menu-popover', className)}
    >
      <div
        ref={listRef}
        role="menu"
        aria-label={ariaLabel}
        aria-orientation="vertical"
        className="wd-menu"
        onKeyDown={onKeyDown}
      >
        {items.map((item, i) => {
          if (item.type === 'separator')
            return <div key={item.id ?? `sep-${i}`} role="separator" className="wd-menu-sep" />;
          if (item.type === 'header')
            return (
              <div key={item.id ?? `hdr-${i}`} role="presentation" className="wd-menu-header">
                {item.label}
              </div>
            );
          if (item.type === 'custom')
            return <div key={item.id}>{item.render(() => onClose('select'))}</div>;
          if (!isAction(item)) return null;
          return (
            <MenuItem
              key={item.id}
              item={item}
              submenuOpen={submenu === item.id}
              onSubmenu={(openSub) => setSubmenu(openSub ? item.id : null)}
              onDone={() => onClose('select')}
            />
          );
        })}
      </div>
    </Popover>
  );
}

function menuRows(listRef: RefObject<HTMLDivElement | null>): HTMLElement[] {
  const list = listRef.current;
  if (!list) return [];
  return [...list.querySelectorAll<HTMLElement>('[data-wd-menuitem]')].filter(
    (el) => el.closest('[role="menu"]') === list && el.getAttribute('aria-disabled') !== 'true',
  );
}

function focusItem(listRef: RefObject<HTMLDivElement | null>, index: number) {
  const rows = menuRows(listRef);
  if (!rows.length) return;
  const i = ((index % rows.length) + rows.length) % rows.length;
  rows[i]?.focus();
}

export interface MenuItemProps {
  item: MenuActionDef;
  submenuOpen?: boolean;
  onSubmenu?(open: boolean): void;
  /** Called after the item ran, so the whole menu chain can close. */
  onDone?(): void;
}

/** One menu row. Resolves label/enabled/checked/shortcut from its command, if any. */
export function MenuItem({ item, submenuOpen = false, onSubmenu, onDone }: MenuItemProps) {
  const state = useCommand(item.command);
  const ref = useRef<HTMLDivElement>(null);
  const label = item.label ?? state?.label ?? item.id;
  const disabled = item.disabled ?? (state ? !state.enabled : false);
  const checked = item.checked ?? state?.checked;
  const shortcut = item.shortcut ?? state?.shortcut;
  const hasSub = !!item.items?.length;
  const checkable =
    checked !== undefined && (item.checked !== undefined || !!state?.command?.isChecked);

  const activate = () => {
    if (disabled) return;
    if (hasSub) {
      onSubmenu?.(true);
      return;
    }
    onDone?.();
    if (item.onSelect) item.onSelect();
    else if (state) void state.run();
  };

  return (
    <>
      <div
        ref={ref}
        data-wd-menuitem=""
        role={checkable ? 'menuitemcheckbox' : 'menuitem'}
        aria-checked={checkable ? !!checked : undefined}
        aria-disabled={disabled || undefined}
        aria-haspopup={hasSub ? 'menu' : undefined}
        aria-expanded={hasSub ? submenuOpen : undefined}
        aria-keyshortcuts={shortcut}
        title={item.description}
        tabIndex={-1}
        className={cx('wd-menu-item', disabled && 'is-disabled', submenuOpen && 'is-open')}
        onClick={activate}
        onMouseEnter={() => {
          ref.current?.focus();
          if (hasSub) onSubmenu?.(true);
        }}
        onKeyDown={(event) => {
          if (event.key === 'Enter' || event.key === ' ') {
            event.preventDefault();
            activate();
          } else if (event.key === 'ArrowRight' && hasSub) {
            event.preventDefault();
            onSubmenu?.(true);
          }
        }}
      >
        <span className="wd-menu-check" aria-hidden="true">
          {checked ? <Icon name="check" size={14} /> : renderIcon(item.icon, 16)}
        </span>
        <span className="wd-menu-label">{label}</span>
        {shortcut && <span className="wd-menu-shortcut">{shortcut}</span>}
        {hasSub && <Icon name="chevronRight" size={12} className="wd-menu-arrow" />}
      </div>
      {hasSub && (
        <Menu
          items={item.items ?? []}
          anchor={ref.current}
          open={submenuOpen}
          portal={false}
          placement="right-start"
          aria-label={label}
          onClose={(reason) => {
            onSubmenu?.(false);
            if (reason === 'select') onDone?.();
          }}
        />
      )}
    </>
  );
}

export interface MenuButtonProps {
  label: string;
  icon?: IconSource;
  items: MenuItemDef[];
  className?: string;
  /** Hide the visible label (it stays the accessible name). */
  iconOnly?: boolean;
  disabled?: boolean;
  title?: string;
}

/** A button that opens a Menu below it. */
export function MenuButton({
  label,
  icon,
  items,
  className,
  iconOnly,
  disabled,
  title,
}: MenuButtonProps) {
  const [anchor, setAnchor] = useState<HTMLButtonElement | null>(null);
  const [open, setOpen] = useState(false);
  return (
    <>
      <button
        ref={setAnchor}
        type="button"
        className={cx('wd-button', 'wd-button--subtle', className)}
        aria-haspopup="menu"
        aria-expanded={open}
        aria-label={iconOnly ? label : undefined}
        title={title}
        disabled={disabled}
        onClick={() => setOpen((o) => !o)}
        onKeyDown={(event) => {
          if (event.key === 'ArrowDown') {
            event.preventDefault();
            setOpen(true);
          }
        }}
      >
        {renderIcon(icon, 16)}
        {!iconOnly && <span>{label}</span>}
        <Icon name="chevronDown" size={10} className="wd-chevron" />
      </button>
      <Menu
        items={items}
        anchor={anchor}
        open={open}
        onClose={() => setOpen(false)}
        aria-label={label}
      />
    </>
  );
}
