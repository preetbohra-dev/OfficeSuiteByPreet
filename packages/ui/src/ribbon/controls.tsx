import { useState, type ReactNode } from 'react';
import { useCommand, useCommandContext } from '../commands';
import { Icon, renderIcon, type IconSource } from '../icons';
import { Menu, MenuItem } from '../primitives/Menu';
import { Popover } from '../primitives/Popover';
import { ComboBox } from '../primitives/fields';
import { Tooltip } from '../primitives/Tooltip';
import { cx } from '../util';
import { ColorPalette } from './ColorPicker';
import { galleryColumns, packControls, rowChildSize, type RibbonColumn } from './layout';
import type {
  ColorControl,
  ComboControl,
  ControlSize,
  GalleryControl,
  GroupSize,
  MenuControl,
  RibbonControl,
  RibbonGroup,
  SplitControl,
  ToggleControl,
  ButtonControl,
} from './types';

function ButtonFace({
  icon,
  label,
  size,
  arrow,
}: {
  icon: IconSource | undefined;
  label: string;
  size: ControlSize;
  arrow?: boolean;
}) {
  return (
    <>
      {renderIcon(icon, size === 'large' ? 32 : 16)}
      {size !== 'small' && <span className="wd-rb-label">{label}</span>}
      {arrow && <Icon name="chevronDown" size={10} className="wd-chevron" />}
    </>
  );
}

function CommandButton({
  control,
  size,
}: {
  control: ButtonControl | ToggleControl;
  size: ControlSize;
}) {
  const state = useCommand(control.command);
  const label = control.label ?? state.label;
  const toggle = control.type === 'toggle';
  return (
    <Tooltip title={label} shortcut={state.shortcut} description={control.description}>
      <button
        type="button"
        data-ktid={control.id}
        data-rb-focus=""
        className={cx('wd-rb-btn', `wd-rb-btn--${size}`, toggle && state.checked && 'is-checked')}
        disabled={!state.enabled}
        aria-label={size === 'small' ? label : undefined}
        aria-pressed={toggle ? state.checked : undefined}
        aria-keyshortcuts={state.shortcut}
        onClick={() => void state.run()}
      >
        <ButtonFace icon={control.icon} label={label} size={size} />
      </button>
    </Tooltip>
  );
}

function SplitButton({ control, size }: { control: SplitControl; size: ControlSize }) {
  const state = useCommand(control.command);
  const label = control.label ?? state.label;
  const [anchor, setAnchor] = useState<HTMLDivElement | null>(null);
  const [open, setOpen] = useState(false);
  return (
    <div
      ref={setAnchor}
      className={cx('wd-rb-split', `wd-rb-split--${size}`, state.checked && 'is-checked')}
    >
      <Tooltip title={label} shortcut={state.shortcut} description={control.description}>
        <button
          type="button"
          data-ktid={control.id}
          data-rb-focus=""
          className={cx('wd-rb-btn', `wd-rb-btn--${size}`, 'wd-rb-split-main')}
          disabled={!state.enabled}
          // Large split buttons show their label on the arrow half, so name this half too.
          aria-label={size === 'medium' ? undefined : label}
          aria-keyshortcuts={state.shortcut}
          onClick={() => void state.run()}
        >
          {renderIcon(control.icon, size === 'large' ? 32 : 16)}
          {size === 'medium' && <span className="wd-rb-label">{label}</span>}
        </button>
      </Tooltip>
      <button
        type="button"
        data-rb-focus=""
        className="wd-rb-split-arrow"
        aria-label={`${label} options`}
        aria-haspopup="menu"
        aria-expanded={open}
        disabled={!state.enabled}
        onClick={() => setOpen((o) => !o)}
      >
        {size === 'large' && <span className="wd-rb-label">{label}</span>}
        <Icon name="chevronDown" size={10} className="wd-chevron" />
      </button>
      <Menu
        items={control.items}
        anchor={anchor}
        open={open}
        onClose={() => setOpen(false)}
        aria-label={label}
      />
    </div>
  );
}

function MenuDropdown({ control, size }: { control: MenuControl; size: ControlSize }) {
  const [anchor, setAnchor] = useState<HTMLButtonElement | null>(null);
  const [open, setOpen] = useState(false);
  return (
    <>
      <Tooltip title={control.label} description={control.description}>
        <button
          ref={setAnchor}
          type="button"
          data-ktid={control.id}
          data-rb-focus=""
          className={cx('wd-rb-btn', `wd-rb-btn--${size}`)}
          aria-label={size === 'small' ? control.label : undefined}
          aria-haspopup="menu"
          aria-expanded={open}
          onClick={() => setOpen((o) => !o)}
          onKeyDown={(e) => {
            if (e.key === 'ArrowDown') {
              e.preventDefault();
              setOpen(true);
            }
          }}
        >
          <ButtonFace icon={control.icon} label={control.label} size={size} arrow />
        </button>
      </Tooltip>
      <Menu
        items={control.items}
        anchor={anchor}
        open={open}
        onClose={() => setOpen(false)}
        aria-label={control.label}
      />
    </>
  );
}

function RibbonCombo({ control, size }: { control: ComboControl; size: ControlSize }) {
  const state = useCommand(control.command);
  const width = control.width ?? 120;
  return (
    <Tooltip title={control.label} shortcut={state?.shortcut} description={control.description}>
      <ComboBox
        aria-label={control.label}
        value={control.value}
        options={control.options}
        onChange={control.onChange}
        editable={control.editable}
        width={size === 'small' ? Math.round(width * 0.7) : width}
        disabled={state ? !state.enabled : false}
        renderOption={control.renderOption}
        className="wd-rb-combo"
        inputProps={{ 'data-ktid': control.id, 'data-rb-focus': '' }}
      />
    </Tooltip>
  );
}

function ColorButton({ control }: { control: ColorControl }) {
  const state = useCommand(control.command);
  const [anchor, setAnchor] = useState<HTMLDivElement | null>(null);
  const [open, setOpen] = useState(false);
  const enabled = state ? state.enabled : true;
  return (
    <div ref={setAnchor} className="wd-rb-split wd-rb-split--small wd-rb-color">
      <Tooltip title={control.label} shortcut={state?.shortcut} description={control.description}>
        <button
          type="button"
          data-rb-focus=""
          className="wd-rb-btn wd-rb-btn--small wd-rb-split-main"
          aria-label={control.label}
          disabled={!enabled}
          onClick={() => control.onChange(control.value)}
        >
          <span className="wd-rb-color-face">
            {renderIcon(control.icon, 16)}
            <span
              className="wd-rb-color-bar"
              style={{ background: control.value ?? 'var(--wd-text)' }}
            />
          </span>
        </button>
      </Tooltip>
      <button
        type="button"
        data-ktid={control.id}
        data-rb-focus=""
        className="wd-rb-split-arrow"
        aria-label={`${control.label} options`}
        aria-haspopup="dialog"
        aria-expanded={open}
        disabled={!enabled}
        onClick={() => setOpen((o) => !o)}
      >
        <Icon name="chevronDown" size={10} className="wd-chevron" />
      </button>
      <Popover
        anchor={anchor}
        open={open}
        onClose={() => setOpen(false)}
        role="dialog"
        aria-label={control.label}
      >
        <ColorPalette
          value={control.value}
          automaticLabel={control.automaticLabel}
          onPick={(color) => {
            setOpen(false);
            control.onChange(color);
          }}
          onMoreColors={
            control.onMoreColors &&
            (() => {
              setOpen(false);
              control.onMoreColors?.();
            })
          }
        />
      </Popover>
    </div>
  );
}

function GalleryTile({
  item,
  selected,
  width,
  onPicked,
}: {
  item: GalleryControl['items'][number];
  selected: boolean;
  width: number;
  onPicked?(): void;
}) {
  const { execute } = useCommandContext();
  return (
    <button
      type="button"
      role="option"
      aria-selected={selected}
      className={cx('wd-gallery-item', selected && 'is-selected')}
      style={{ width }}
      title={item.label}
      onClick={() => {
        onPicked?.();
        if (item.onSelect) item.onSelect();
        else if (item.command) void execute(item.command);
      }}
    >
      {item.preview ?? item.label}
    </button>
  );
}

function Gallery({ control, size }: { control: GalleryControl; size: ControlSize }) {
  const cols = galleryColumns(control.columns ?? 4, size);
  const itemWidth = control.itemWidth ?? 72;
  const [row, setRow] = useState(0);
  const [anchor, setAnchor] = useState<HTMLElement | null>(null);
  const [open, setOpen] = useState(false);
  const rows = cols ? Math.ceil(control.items.length / cols) : 0;
  const visible = cols ? control.items.slice(row * cols, row * cols + cols) : [];

  const expanded = (
    <Popover
      anchor={anchor}
      open={open}
      onClose={() => setOpen(false)}
      className="wd-gallery-popover"
    >
      <div
        role="listbox"
        aria-label={control.label}
        className="wd-gallery-grid"
        style={{ gridTemplateColumns: `repeat(${Math.max(cols, 4)}, ${itemWidth}px)` }}
      >
        {control.items.map((item) => (
          <GalleryTile
            key={item.id}
            item={item}
            width={itemWidth}
            selected={item.id === control.selected}
            onPicked={() => setOpen(false)}
          />
        ))}
      </div>
      {control.menuItems?.length ? (
        <div role="menu" aria-label={control.label} className="wd-menu wd-gallery-menu">
          {control.menuItems.map((item) =>
            item.type === undefined || item.type === 'item' ? (
              <MenuItem key={item.id} item={item} onDone={() => setOpen(false)} />
            ) : null,
          )}
        </div>
      ) : null}
    </Popover>
  );

  if (!cols) {
    return (
      <>
        <button
          ref={setAnchor}
          type="button"
          data-ktid={control.id}
          data-rb-focus=""
          className="wd-rb-btn wd-rb-btn--large"
          aria-haspopup="listbox"
          aria-expanded={open}
          onClick={() => setOpen((o) => !o)}
        >
          <ButtonFace icon={control.icon ?? 'styles'} label={control.label} size="large" arrow />
        </button>
        {expanded}
      </>
    );
  }

  return (
    <div ref={setAnchor} className="wd-gallery" data-ktid={control.id}>
      <div role="listbox" aria-label={control.label} className="wd-gallery-row">
        {visible.map((item) => (
          <GalleryTile
            key={item.id}
            item={item}
            width={itemWidth}
            selected={item.id === control.selected}
          />
        ))}
      </div>
      <div className="wd-gallery-scroll">
        <button
          type="button"
          tabIndex={-1}
          aria-label="Previous row"
          disabled={row === 0}
          onClick={() => setRow((r) => Math.max(0, r - 1))}
        >
          <Icon name="chevronUp" size={10} />
        </button>
        <button
          type="button"
          tabIndex={-1}
          aria-label="Next row"
          disabled={row >= rows - 1}
          onClick={() => setRow((r) => Math.min(rows - 1, r + 1))}
        >
          <Icon name="chevronDown" size={10} />
        </button>
        <button
          type="button"
          data-rb-focus=""
          aria-label={`More ${control.label}`}
          aria-haspopup="listbox"
          aria-expanded={open}
          onClick={() => setOpen((o) => !o)}
        >
          <Icon name="more" size={10} />
        </button>
      </div>
      {expanded}
    </div>
  );
}

export function RibbonControlView({
  control,
  size,
}: {
  control: RibbonControl;
  size: ControlSize;
}): ReactNode {
  switch (control.type) {
    case 'button':
    case 'toggle':
      return <CommandButton control={control} size={size} />;
    case 'split':
      return <SplitButton control={control} size={size} />;
    case 'menu':
      return <MenuDropdown control={control} size={size} />;
    case 'combo':
      return <RibbonCombo control={control} size={size} />;
    case 'color':
      return <ColorButton control={control} />;
    case 'gallery':
      return <Gallery control={control} size={size} />;
    case 'separator':
      return <div className="wd-rb-sep" role="separator" aria-orientation="vertical" />;
    case 'row':
      return (
        <div className="wd-rb-row">
          {control.controls.map((c) => (
            <RibbonControlView key={c.id} control={c} size={rowChildSize(c, size)} />
          ))}
        </div>
      );
    case 'custom':
      return <div style={{ width: control.width }}>{control.render(size)}</div>;
  }
}

function Column({ column }: { column: RibbonColumn }) {
  if (column.kind === 'single')
    return <RibbonControlView control={column.item.control} size={column.item.size} />;
  return (
    <div className="wd-rb-stack">
      {column.items.map((i) => (
        <RibbonControlView key={i.control.id} control={i.control} size={i.size} />
      ))}
    </div>
  );
}

function DialogLauncher({ group }: { group: RibbonGroup & { dialogLauncher: string } }) {
  const state = useCommand(group.dialogLauncher);
  return (
    <Tooltip title={`${group.label} settings`} shortcut={state.shortcut} description={state.label}>
      <button
        type="button"
        data-ktid={`launcher:${group.id}`}
        className="wd-rb-launcher"
        aria-label={`${group.label} settings`}
        disabled={!state.enabled}
        onClick={() => void state.run()}
      >
        <Icon name="dialogLauncher" size={10} />
      </button>
    </Tooltip>
  );
}

function GroupContent({
  group,
  size,
}: {
  group: RibbonGroup;
  size: Exclude<GroupSize, 'collapsed'>;
}) {
  return (
    <>
      <div className="wd-rb-group-body">
        {packControls(group.controls, size).map((column, i) => (
          <Column key={i} column={column} />
        ))}
      </div>
      <div className="wd-rb-group-label">
        <span>{group.label}</span>
        {group.dialogLauncher && (
          <DialogLauncher group={group as RibbonGroup & { dialogLauncher: string }} />
        )}
      </div>
    </>
  );
}

/** One ribbon group at a given size; `collapsed` renders a dropdown with the full group. */
export function RibbonGroupView({ group, size }: { group: RibbonGroup; size: GroupSize }) {
  const [anchor, setAnchor] = useState<HTMLButtonElement | null>(null);
  const [open, setOpen] = useState(false);
  if (size === 'collapsed') {
    return (
      <div role="group" aria-label={group.label} className="wd-rb-group wd-rb-group--collapsed">
        <button
          ref={setAnchor}
          type="button"
          data-ktid={`group:${group.id}`}
          data-rb-focus=""
          className="wd-rb-btn wd-rb-btn--large"
          aria-haspopup="dialog"
          aria-expanded={open}
          onClick={() => setOpen((o) => !o)}
        >
          <ButtonFace icon={group.icon ?? 'more'} label={group.label} size="large" arrow />
        </button>
        <Popover
          anchor={anchor}
          open={open}
          onClose={() => setOpen(false)}
          role="dialog"
          aria-label={group.label}
          className="wd-rb-group-popover"
        >
          <div role="group" aria-label={group.label} className="wd-rb-group">
            <GroupContent group={group} size="large" />
          </div>
        </Popover>
      </div>
    );
  }
  return (
    <div
      role="group"
      aria-label={group.label}
      className={cx('wd-rb-group', `wd-rb-group--${size}`)}
      data-group-id={group.id}
    >
      <GroupContent group={group} size={size} />
    </div>
  );
}
