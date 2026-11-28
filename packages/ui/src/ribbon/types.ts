import type { ReactNode } from 'react';
import type { IconSource } from '../icons';
import type { MenuItemDef } from '../primitives/Menu';

/**
 * Declarative ribbon definition: tabs → groups → controls. Controls name registry
 * commands; the ribbon reads labels, enabled/checked state and shortcuts from there.
 */

interface ControlBase {
  id: string;
  /** Overrides the command label. */
  label?: string;
  icon?: IconSource;
  /** Super-tooltip text. */
  description?: string;
  /** Explicit KeyTip letters; otherwise assigned automatically from the label. */
  keytip?: string;
}

export interface ButtonControl extends ControlBase {
  type: 'button';
  command: string;
  /** Preferred size when the group has room. Large buttons shrink as the window narrows. */
  size?: 'large' | 'small';
}

/** Same as a button but rendered with aria-pressed from the command's `isChecked`. */
export interface ToggleControl extends ControlBase {
  type: 'toggle';
  command: string;
  size?: 'large' | 'small';
}

export interface SplitControl extends ControlBase {
  type: 'split';
  /** Main action. */
  command: string;
  items: MenuItemDef[];
  size?: 'large' | 'small';
}

export interface MenuControl extends ControlBase {
  type: 'menu';
  label: string;
  items: MenuItemDef[];
  size?: 'large' | 'small';
}

export interface ComboControl extends ControlBase {
  type: 'combo';
  label: string;
  value: string;
  options: string[];
  onChange(value: string): void;
  editable?: boolean;
  width?: number;
  /** Optional command for enabled state. */
  command?: string;
  renderOption?(option: string): ReactNode;
}

export interface ColorControl extends ControlBase {
  type: 'color';
  label: string;
  /** Current colour, CSS colour string, or `null` for "Automatic"/"No colour". */
  value: string | null;
  onChange(color: string | null): void;
  /** Wire the "More Colors…" entry to an app dialog. */
  onMoreColors?(): void;
  /** Label for the null choice; defaults to "Automatic". */
  automaticLabel?: string;
  command?: string;
}

export interface GalleryItem {
  id: string;
  label: string;
  /** Visual preview; defaults to the label. */
  preview?: ReactNode;
  command?: string;
  onSelect?(): void;
}

export interface GalleryControl extends ControlBase {
  type: 'gallery';
  label: string;
  items: GalleryItem[];
  selected?: string;
  /** Item tile width in px (default 72). */
  itemWidth?: number;
  /** Visible columns when the group is at full size (default 4). */
  columns?: number;
  /** Extra entries under the expanded gallery, e.g. "Create a Style". */
  menuItems?: MenuItemDef[];
}

export interface SeparatorControl {
  type: 'separator';
  id: string;
}

/** Lays its children out in one horizontal row (e.g. B I U S x₂ x²). */
export interface RowControl {
  type: 'row';
  id: string;
  controls: RibbonControl[];
}

/** Escape hatch for app-specific widgets. */
export interface CustomControl {
  type: 'custom';
  id: string;
  width: number;
  render(size: ControlSize): ReactNode;
}

export type RibbonControl =
  | ButtonControl
  | ToggleControl
  | SplitControl
  | MenuControl
  | ComboControl
  | ColorControl
  | GalleryControl
  | SeparatorControl
  | RowControl
  | CustomControl;

/** large = icon over label; medium = small icon + label; small = icon only. */
export type ControlSize = 'large' | 'medium' | 'small';

/** Group sizes, from widest to narrowest. `collapsed` = one dropdown button. */
export type GroupSize = 'large' | 'medium' | 'small' | 'collapsed';

export interface RibbonGroup {
  id: string;
  label: string;
  /** Shown on the collapsed group button. */
  icon?: IconSource;
  keytip?: string;
  controls: RibbonControl[];
  /** Command for the small corner button that opens the group's dialog. */
  dialogLauncher?: string;
  /**
   * Collapse order: lower values shrink first. Ties shrink right to left, like Office.
   * Defaults to 0.
   */
  priority?: number;
}

export interface ContextualSet {
  /** Tabs sharing an id are grouped under one heading, e.g. "Table". */
  id: string;
  label: string;
  /** Accent colour of the tab and heading. */
  color?: string;
}

export interface RibbonTab {
  id: string;
  label: string;
  keytip?: string;
  groups: RibbonGroup[];
  /** Contextual tabs appear only while `visible` is true (e.g. a table is selected). */
  contextual?: ContextualSet;
  visible?: boolean;
}

export interface RibbonDefinition {
  tabs: RibbonTab[];
  /** The leftmost "File" tab, which opens the Backstage view. */
  fileTab?: { label?: string; keytip?: string; onOpen(): void };
}
