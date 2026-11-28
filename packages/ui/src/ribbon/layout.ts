import type { ControlSize, GroupSize, RibbonControl, RibbonGroup } from './types';

/*
 * Pure ribbon layout: what size each control renders at, how controls pack into
 * columns, how wide a group is at each size, and which size each group gets for the
 * available width. No DOM access, so it is unit-tested directly.
 */

export const GROUP_SIZES: readonly GroupSize[] = ['large', 'medium', 'small', 'collapsed'];

const RANK: Record<GroupSize, number> = { large: 0, medium: 1, small: 2, collapsed: 3 };

/** Rows in a stacked column of small controls. */
export const STACK_ROWS = 3;

export function controlSize(control: RibbonControl, group: GroupSize): ControlSize {
  switch (control.type) {
    case 'button':
    case 'toggle':
    case 'split':
    case 'menu':
      if (group === 'large' || group === 'collapsed')
        return control.size === 'large' ? 'large' : 'medium';
      return group;
    case 'color':
      return 'small';
    case 'gallery':
      return group === 'small' ? 'small' : group === 'medium' ? 'medium' : 'large';
    case 'combo':
      return group === 'small' ? 'small' : 'medium';
    default:
      return group === 'collapsed' ? 'large' : group;
  }
}

/** Controls inside a row are icon-only; combos keep their text box. */
export function rowChildSize(control: RibbonControl, rowSize: ControlSize): ControlSize {
  if (control.type === 'combo') return rowSize === 'small' ? 'small' : 'medium';
  return 'small';
}

/** Visible gallery columns for a rendered size; `small` shows a dropdown button instead. */
export function galleryColumns(columns: number, size: ControlSize): number {
  if (size === 'large') return columns;
  if (size === 'medium') return Math.max(1, columns - 2);
  return 0;
}

export interface PlacedControl {
  control: RibbonControl;
  size: ControlSize;
}

/** A column of the group body: one large control, or up to three stacked small ones. */
export type RibbonColumn =
  { kind: 'single'; item: PlacedControl } | { kind: 'stack'; items: PlacedControl[] };

function standsAlone(control: RibbonControl, size: ControlSize): boolean {
  return (
    control.type === 'separator' ||
    control.type === 'gallery' ||
    (size === 'large' && control.type !== 'row' && control.type !== 'combo')
  );
}

export function packControls(controls: RibbonControl[], group: GroupSize): RibbonColumn[] {
  const columns: RibbonColumn[] = [];
  let stack: PlacedControl[] = [];
  const flush = () => {
    if (stack.length) columns.push({ kind: 'stack', items: stack });
    stack = [];
  };
  for (const control of controls) {
    const size = controlSize(control, group);
    if (standsAlone(control, size)) {
      flush();
      columns.push({ kind: 'single', item: { control, size } });
    } else {
      stack.push({ control, size });
      if (stack.length === STACK_ROWS) flush();
    }
  }
  flush();
  return columns;
}

/** Rough text width at the ribbon's 12px UI font. */
export function textWidth(text: string): number {
  return Math.ceil(text.length * 6.2);
}

export type LabelOf = (control: RibbonControl) => string;

const DROPDOWN_ARROW = 12;

export function controlWidth(control: RibbonControl, size: ControlSize, labelOf: LabelOf): number {
  const hasArrow = control.type === 'split' || control.type === 'menu' || control.type === 'color';
  switch (control.type) {
    case 'separator':
      return 9;
    case 'custom':
      return control.width;
    case 'combo': {
      const width = control.width ?? 120;
      return size === 'small' ? Math.round(width * 0.7) : width;
    }
    case 'gallery': {
      const cols = galleryColumns(control.columns ?? 4, size);
      if (cols === 0) return Math.max(48, Math.min(textWidth(control.label), 80) + 8);
      return cols * (control.itemWidth ?? 72) + 20;
    }
    case 'row':
      return control.controls.reduce(
        (sum, c) => sum + controlWidth(c, rowChildSize(c, size), labelOf) + 1,
        0,
      );
    default: {
      const label = labelOf(control);
      if (size === 'large') return Math.max(44, Math.min(textWidth(label), 80)) + 8;
      if (size === 'medium') return 22 + textWidth(label) + 10 + (hasArrow ? DROPDOWN_ARROW : 0);
      return 26 + (hasArrow ? DROPDOWN_ARROW : 0);
    }
  }
}

const GROUP_PADDING = 12;
const COLUMN_GAP = 4;
const LAUNCHER = 18;

/** Estimated width of a group at every size. */
export function estimateGroupWidths(
  group: RibbonGroup,
  labelOf: LabelOf,
): Record<GroupSize, number> {
  const labelMin = textWidth(group.label) + 16 + (group.dialogLauncher ? LAUNCHER : 0);
  const at = (size: Exclude<GroupSize, 'collapsed'>) => {
    const columns = packControls(group.controls, size);
    const body = columns.reduce((sum, column) => {
      const items = column.kind === 'single' ? [column.item] : column.items;
      const width = Math.max(...items.map((i) => controlWidth(i.control, i.size, labelOf)));
      return sum + width + COLUMN_GAP;
    }, 0);
    return Math.max(labelMin, body - COLUMN_GAP + GROUP_PADDING);
  };
  const large = at('large');
  const medium = Math.min(large, at('medium'));
  const small = Math.min(medium, at('small'));
  const collapsed = Math.min(small, Math.max(56, Math.min(textWidth(group.label), 90) + 16));
  return { large, medium, small, collapsed };
}

export interface GroupMeasure {
  id: string;
  widths: Record<GroupSize, number>;
  /** Lower shrinks first; ties shrink from the right. Defaults to 0. */
  priority?: number;
}

/**
 * Chooses a size per group so the row fits `available` px, shrinking progressively like
 * Office: every group steps down to medium (lowest priority / rightmost first) before any
 * goes small, and small before any collapses into a dropdown. Returns sizes in input order.
 */
export function computeGroupSizes(groups: GroupMeasure[], available: number): GroupSize[] {
  const sizes: GroupSize[] = groups.map(() => 'large');
  let total = groups.reduce((sum, g) => sum + g.widths.large, 0);
  const order = groups
    .map((g, index) => ({ index, priority: g.priority ?? 0 }))
    .sort((a, b) => a.priority - b.priority || b.index - a.index)
    .map((g) => g.index);

  for (const level of GROUP_SIZES.slice(1)) {
    for (const i of order) {
      if (total <= available) return sizes;
      const group = groups[i];
      const current = sizes[i];
      if (!group || !current || RANK[current] >= RANK[level]) continue;
      total += group.widths[level] - group.widths[current];
      sizes[i] = level;
    }
  }
  return sizes;
}
