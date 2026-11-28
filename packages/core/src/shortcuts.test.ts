import { describe, expect, it } from 'vitest';
import { formatShortcut, matchesShortcut, parseShortcut, toAccelerator } from './shortcuts';

const key = (
  k: string,
  mods: Partial<Record<'ctrl' | 'meta' | 'alt' | 'shift', boolean>> = {},
) => ({
  key: k,
  ctrlKey: !!mods.ctrl,
  metaKey: !!mods.meta,
  altKey: !!mods.alt,
  shiftKey: !!mods.shift,
});

describe('parseShortcut', () => {
  it('parses modifiers and key', () => {
    expect(parseShortcut('Mod+Shift+S')).toEqual({
      mod: true,
      ctrl: false,
      alt: false,
      shift: true,
      key: 's',
    });
  });

  it('handles aliases and the plus key', () => {
    expect(parseShortcut('Ctrl+Esc').key).toBe('escape');
    expect(parseShortcut('Mod++').key).toBe('+');
  });

  it('rejects modifier-only and multi-key shortcuts', () => {
    expect(() => parseShortcut('Mod+Shift')).toThrow();
    expect(() => parseShortcut('A+B')).toThrow();
  });
});

describe('matchesShortcut', () => {
  const save = parseShortcut('Mod+S');

  it('maps Mod to Cmd on mac and Ctrl on windows', () => {
    expect(matchesShortcut(save, key('s', { meta: true }), 'mac')).toBe(true);
    expect(matchesShortcut(save, key('s', { ctrl: true }), 'mac')).toBe(false);
    expect(matchesShortcut(save, key('s', { ctrl: true }), 'windows')).toBe(true);
    expect(matchesShortcut(save, key('s', { meta: true }), 'windows')).toBe(false);
  });

  it('requires exact modifiers', () => {
    expect(matchesShortcut(save, key('S', { ctrl: true, shift: true }), 'windows')).toBe(false);
  });
});

describe('formatShortcut', () => {
  it('formats per platform', () => {
    const chord = parseShortcut('Mod+Shift+S');
    expect(formatShortcut(chord, 'mac')).toBe('⇧⌘S');
    expect(formatShortcut(chord, 'windows')).toBe('Ctrl+Shift+S');
    expect(formatShortcut(parseShortcut('F5'), 'windows')).toBe('F5');
  });

  it('builds Electron accelerators', () => {
    expect(toAccelerator(parseShortcut('Mod+Shift+Left'))).toBe('CmdOrCtrl+Shift+Left');
  });
});
