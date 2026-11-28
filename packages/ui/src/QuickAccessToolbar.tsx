import { useState } from 'react';
import { commandState, useCommandContext } from './commands';
import { Icon, renderIcon, type IconSource } from './icons';
import { Menu, type MenuItemDef } from './primitives/Menu';
import { Tooltip } from './primitives/Tooltip';
import { cx } from './util';

export const DEFAULT_QAT_COMMANDS = ['file.save', 'edit.undo', 'edit.redo'];

const DEFAULT_ICONS: Record<string, IconSource> = {
  'file.save': 'save',
  'edit.undo': 'undo',
  'edit.redo': 'redo',
  'file.new': 'newDocument',
  'file.open': 'folderOpen',
  'file.print': 'print',
  'review.spelling': 'spelling',
};

export interface QuickAccessToolbarProps {
  /** Command ids shown, in order. Defaults to Save, Undo, Redo. */
  commands?: string[];
  /** Commands offered in the customise menu; defaults to `commands`. */
  available?: string[];
  /** Called with the new list when the user toggles an entry in the customise menu. */
  onChange?(commands: string[]): void;
  icons?: Record<string, IconSource>;
  className?: string;
}

/** Small command buttons in the title bar, with a "Customize" dropdown. */
export function QuickAccessToolbar({
  commands = DEFAULT_QAT_COMMANDS,
  available,
  onChange,
  icons,
  className,
}: QuickAccessToolbarProps) {
  const value = useCommandContext();
  const [anchor, setAnchor] = useState<HTMLButtonElement | null>(null);
  const [open, setOpen] = useState(false);
  const iconOf = (id: string) => icons?.[id] ?? DEFAULT_ICONS[id] ?? 'more';
  const choices = available ?? commands;

  const menu: MenuItemDef[] = [
    { type: 'header', label: 'Customize Quick Access Toolbar' },
    ...choices.map<MenuItemDef>((id) => ({
      id,
      label: commandState(value, id).label,
      checked: commands.includes(id),
      onSelect: () =>
        onChange?.(
          commands.includes(id)
            ? commands.filter((c) => c !== id)
            : choices.filter((c) => c === id || commands.includes(c)),
        ),
    })),
  ];

  return (
    <div role="toolbar" aria-label="Quick Access Toolbar" className={cx('wd-qat', className)}>
      {commands.map((id) => {
        const state = commandState(value, id);
        return (
          <Tooltip key={id} title={state.label} shortcut={state.shortcut}>
            <button
              type="button"
              className="wd-qat-btn"
              aria-label={state.label}
              aria-keyshortcuts={state.shortcut}
              disabled={!state.enabled}
              onClick={() => void state.run()}
            >
              {renderIcon(iconOf(id), 16)}
            </button>
          </Tooltip>
        );
      })}
      {onChange && (
        <>
          <button
            ref={setAnchor}
            type="button"
            className="wd-qat-btn wd-qat-more"
            aria-label="Customize Quick Access Toolbar"
            aria-haspopup="menu"
            aria-expanded={open}
            onClick={() => setOpen((o) => !o)}
          >
            <Icon name="chevronDown" size={10} />
          </button>
          <Menu
            items={menu}
            anchor={anchor}
            open={open}
            onClose={() => setOpen(false)}
            aria-label="Customize Quick Access Toolbar"
          />
        </>
      )}
    </div>
  );
}
