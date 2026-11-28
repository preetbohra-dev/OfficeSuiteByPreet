import type { LabelOf } from './layout';
import type { GroupSize, RibbonControl, RibbonTab } from './types';

/*
 * KeyTips: the letter badges shown after pressing and releasing Alt. Pure helpers to
 * assign prefix-free letters and to resolve typed letters to a target.
 */

export interface KeyTipTarget {
  id: string;
  label: string;
  /** Explicit letters; trusted to be unique and prefix-free. */
  keytip?: string;
}

const ALPHABET = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ';

function letters(label: string): string[] {
  const out: string[] = [];
  for (const ch of label.toUpperCase()) {
    if (/[A-Z0-9]/.test(ch) && !out.includes(ch)) out.push(ch);
  }
  return out;
}

/**
 * Assigns KeyTips: explicit ones first, then the first free letter of each label, then
 * two-letter tips whose first letter is not itself a tip, so no tip prefixes another.
 */
export function assignKeyTips(
  targets: KeyTipTarget[],
  reserved: string[] = [],
): Map<string, string> {
  const result = new Map<string, string>();
  const used = new Set<string>(reserved.map((r) => r.toUpperCase()));
  for (const t of targets) {
    if (t.keytip) {
      const tip = t.keytip.toUpperCase();
      result.set(t.id, tip);
      used.add(tip);
    }
  }
  const isPrefixOfUsed = (tip: string) =>
    [...used].some((u) => u.length > tip.length && u.startsWith(tip));
  const pending: KeyTipTarget[] = [];
  for (const t of targets) {
    if (result.has(t.id)) continue;
    const single = letters(t.label).find((c) => !used.has(c) && !isPrefixOfUsed(c));
    if (single) {
      result.set(t.id, single);
      used.add(single);
    } else pending.push(t);
  }
  for (const t of pending) {
    const firsts = [...letters(t.label), ...ALPHABET];
    let tip: string | undefined;
    for (const a of firsts) {
      if (used.has(a)) continue;
      const b = [...ALPHABET].find((c) => !used.has(a + c));
      if (b) {
        tip = a + b;
        break;
      }
    }
    // Every first letter is taken as a single tip: fall back to digits after "Z"-style tips.
    tip ??= `${result.size}`;
    result.set(t.id, tip);
    used.add(tip);
  }
  return result;
}

export type KeyTipMatch = { kind: 'exact'; id: string } | { kind: 'partial' } | { kind: 'none' };

/** Resolves the letters typed so far against the visible tips. */
export function matchKeyTip(tips: Map<string, string>, typed: string): KeyTipMatch {
  const q = typed.toUpperCase();
  let partial = false;
  for (const [id, tip] of tips) {
    if (tip === q) return { kind: 'exact', id };
    if (tip.startsWith(q)) partial = true;
  }
  return partial ? { kind: 'partial' } : { kind: 'none' };
}

export const FILE_TAB_ID = 'file';

/** Targets on the tab row: the File tab plus every visible tab. */
export function tabTargets(
  tabs: RibbonTab[],
  fileTab?: { label?: string; keytip?: string },
): KeyTipTarget[] {
  const targets: KeyTipTarget[] = [];
  if (fileTab)
    targets.push({
      id: FILE_TAB_ID,
      label: fileTab.label ?? 'File',
      keytip: fileTab.keytip ?? 'F',
    });
  for (const tab of tabs)
    targets.push({ id: `tab:${tab.id}`, label: tab.label, keytip: tab.keytip });
  return targets;
}

function controlTargets(control: RibbonControl, labelOf: LabelOf, out: KeyTipTarget[]) {
  if (control.type === 'separator' || control.type === 'custom') return;
  if (control.type === 'row') {
    for (const c of control.controls) controlTargets(c, labelOf, out);
    return;
  }
  out.push({ id: control.id, label: labelOf(control), keytip: control.keytip });
}

/**
 * Targets inside a tab: controls of expanded groups, dialog launchers (`launcher:<group>`)
 * and collapsed groups (`group:<group>`), which open their dropdown.
 */
export function panelTargets(tab: RibbonTab, sizes: GroupSize[], labelOf: LabelOf): KeyTipTarget[] {
  const out: KeyTipTarget[] = [];
  tab.groups.forEach((group, i) => {
    if (sizes[i] === 'collapsed') {
      out.push({ id: `group:${group.id}`, label: group.label, keytip: group.keytip });
      return;
    }
    for (const control of group.controls) controlTargets(control, labelOf, out);
    if (group.dialogLauncher)
      out.push({ id: `launcher:${group.id}`, label: `${group.label} settings` });
  });
  return out;
}
