import { describe, expect, it } from 'vitest';
import {
  computeGroupSizes,
  controlSize,
  estimateGroupWidths,
  packControls,
  type GroupMeasure,
} from './layout';
import type { RibbonControl, RibbonGroup } from './types';

const w = (large: number, medium: number, small: number, collapsed: number) => ({
  large,
  medium,
  small,
  collapsed,
});

const groups: GroupMeasure[] = [
  { id: 'clipboard', widths: w(100, 80, 50, 40) },
  { id: 'font', widths: w(200, 160, 120, 40) },
  { id: 'paragraph', widths: w(150, 120, 90, 40) },
];

describe('computeGroupSizes', () => {
  it('keeps every group large when there is room', () => {
    expect(computeGroupSizes(groups, 1000)).toEqual(['large', 'large', 'large']);
    expect(computeGroupSizes(groups, 450)).toEqual(['large', 'large', 'large']);
  });

  it('shrinks the rightmost group first', () => {
    // 450 → paragraph to medium saves 30.
    expect(computeGroupSizes(groups, 420)).toEqual(['large', 'large', 'medium']);
    // then font saves 40.
    expect(computeGroupSizes(groups, 380)).toEqual(['large', 'medium', 'medium']);
  });

  it('brings every group to medium before any goes small', () => {
    expect(computeGroupSizes(groups, 360)).toEqual(['medium', 'medium', 'medium']);
    expect(computeGroupSizes(groups, 330)).toEqual(['medium', 'medium', 'small']);
  });

  it('collapses groups into dropdowns last, rightmost first', () => {
    // all small = 260; paragraph collapsed = 210; font collapsed = 130.
    expect(computeGroupSizes(groups, 260)).toEqual(['small', 'small', 'small']);
    expect(computeGroupSizes(groups, 220)).toEqual(['small', 'small', 'collapsed']);
    expect(computeGroupSizes(groups, 140)).toEqual(['small', 'collapsed', 'collapsed']);
    expect(computeGroupSizes(groups, 10)).toEqual(['collapsed', 'collapsed', 'collapsed']);
  });

  it('honours priority before position', () => {
    const prioritised = groups.map((g) => ({ ...g, priority: g.id === 'clipboard' ? -1 : 5 }));
    expect(computeGroupSizes(prioritised, 430)).toEqual(['medium', 'large', 'large']);
  });

  it('handles an empty tab', () => {
    expect(computeGroupSizes([], 100)).toEqual([]);
  });
});

describe('controlSize / packControls', () => {
  const big: RibbonControl = { type: 'button', id: 'paste', command: 'paste', size: 'large' };
  const smalls: RibbonControl[] = ['cut', 'copy', 'painter', 'extra'].map((id) => ({
    type: 'button',
    id,
    command: id,
  }));

  it('maps preferred sizes to group sizes', () => {
    expect(controlSize(big, 'large')).toBe('large');
    expect(controlSize(big, 'medium')).toBe('medium');
    expect(controlSize(big, 'small')).toBe('small');
    expect(controlSize(smalls[0]!, 'large')).toBe('medium');
  });

  it('stacks small controls three per column', () => {
    const columns = packControls([big, ...smalls], 'large');
    expect(columns.map((c) => (c.kind === 'single' ? 1 : c.items.length))).toEqual([1, 3, 1]);
    expect(columns[0]?.kind).toBe('single');
  });

  it('puts a shrunk large button into a stack', () => {
    const columns = packControls([big, ...smalls.slice(0, 2)], 'medium');
    expect(columns).toHaveLength(1);
    expect(columns[0]?.kind).toBe('stack');
  });
});

describe('estimateGroupWidths', () => {
  const group: RibbonGroup = {
    id: 'clipboard',
    label: 'Clipboard',
    dialogLauncher: 'dlg',
    controls: [
      { type: 'button', id: 'paste', command: 'paste', size: 'large' },
      { type: 'button', id: 'cut', command: 'cut' },
      { type: 'button', id: 'copy', command: 'copy' },
      { type: 'button', id: 'painter', command: 'painter' },
    ],
  };
  const labelOf = (c: RibbonControl) => ('command' in c ? (c.command ?? c.id) : c.id);

  it('never grows as the size shrinks', () => {
    const widths = estimateGroupWidths(group, labelOf);
    expect(widths.large).toBeGreaterThanOrEqual(widths.medium);
    expect(widths.medium).toBeGreaterThanOrEqual(widths.small);
    expect(widths.small).toBeGreaterThanOrEqual(widths.collapsed);
    expect(widths.large).toBeGreaterThan(widths.small);
  });
});
