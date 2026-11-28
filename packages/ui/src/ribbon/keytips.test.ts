import { describe, expect, it } from 'vitest';
import { assignKeyTips, matchKeyTip, panelTargets, tabTargets } from './keytips';
import type { RibbonTab } from './types';

describe('assignKeyTips', () => {
  it('keeps explicit tips and uses the first free letter otherwise', () => {
    const tips = assignKeyTips([
      { id: 'home', label: 'Home', keytip: 'H' },
      { id: 'help', label: 'Help' },
      { id: 'insert', label: 'Insert' },
    ]);
    expect(tips.get('home')).toBe('H');
    expect(tips.get('help')).toBe('E');
    expect(tips.get('insert')).toBe('I');
  });

  it('falls back to two letters that no single tip prefixes', () => {
    const tips = assignKeyTips([
      { id: 'a', label: 'AB' },
      { id: 'b', label: 'BA' },
      { id: 'c', label: 'AB' },
    ]);
    const all = [...tips.values()];
    expect(new Set(all).size).toBe(3);
    for (const tip of all) {
      for (const other of all) if (other !== tip) expect(other.startsWith(tip)).toBe(false);
    }
  });

  it('does not hand out a letter that prefixes an explicit tip', () => {
    const tips = assignKeyTips([
      { id: 'painter', label: 'Painter', keytip: 'FP' },
      { id: 'find', label: 'Find' },
    ]);
    expect(tips.get('find')).not.toBe('F');
  });
});

describe('matchKeyTip', () => {
  const tips = new Map([
    ['a', 'F'],
    ['b', 'GA'],
    ['c', 'GB'],
  ]);
  it('resolves exact, partial and missing input', () => {
    expect(matchKeyTip(tips, 'f')).toEqual({ kind: 'exact', id: 'a' });
    expect(matchKeyTip(tips, 'G')).toEqual({ kind: 'partial' });
    expect(matchKeyTip(tips, 'GB')).toEqual({ kind: 'exact', id: 'c' });
    expect(matchKeyTip(tips, 'Z')).toEqual({ kind: 'none' });
  });
});

describe('targets', () => {
  const tab: RibbonTab = {
    id: 'home',
    label: 'Home',
    groups: [
      {
        id: 'g1',
        label: 'Font',
        dialogLauncher: 'font.dialog',
        controls: [
          {
            type: 'row',
            id: 'r',
            controls: [{ type: 'button', id: 'bold', command: 'bold', label: 'Bold' }],
          },
          { type: 'separator', id: 's' },
        ],
      },
      { id: 'g2', label: 'Styles', controls: [{ type: 'button', id: 'x', command: 'x' }] },
    ],
  };

  it('lists the File tab before the tabs', () => {
    expect(tabTargets([tab], { label: 'File' }).map((t) => t.id)).toEqual(['file', 'tab:home']);
  });

  it('flattens rows, adds launchers and replaces collapsed groups', () => {
    const ids = panelTargets(tab, ['large', 'collapsed'], (c) => c.id).map((t) => t.id);
    expect(ids).toEqual(['bold', 'launcher:g1', 'group:g2']);
  });
});
