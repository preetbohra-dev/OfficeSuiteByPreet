export type Platform = 'mac' | 'windows';

export interface KeyChord {
  /** Cmd on macOS, Ctrl elsewhere. */
  mod: boolean;
  ctrl: boolean;
  alt: boolean;
  shift: boolean;
  /** Lower-case key name, e.g. "s", "enter", "f5", "arrowleft". */
  key: string;
}

export interface KeyEventLike {
  key: string;
  ctrlKey: boolean;
  metaKey: boolean;
  altKey: boolean;
  shiftKey: boolean;
}

const KEY_ALIASES: Record<string, string> = {
  esc: 'escape',
  return: 'enter',
  del: 'delete',
  left: 'arrowleft',
  right: 'arrowright',
  up: 'arrowup',
  down: 'arrowdown',
  space: ' ',
  plus: '+',
};

/**
 * Parse a shortcut like "Mod+Shift+S". `Mod` means Cmd on macOS and Ctrl on Windows;
 * `Ctrl` is always the Control key. Throws on an empty or modifier-only string.
 */
export function parseShortcut(text: string): KeyChord {
  const chord: KeyChord = { mod: false, ctrl: false, alt: false, shift: false, key: '' };
  // Split on "+" but keep a trailing "+" as the plus key itself ("Mod++").
  const parts = text.split(/\+(?!$)/);
  for (const raw of parts) {
    const part = raw.trim().toLowerCase();
    if (part === 'mod' || part === 'cmd' || part === 'meta') chord.mod = true;
    else if (part === 'ctrl' || part === 'control') chord.ctrl = true;
    else if (part === 'alt' || part === 'option') chord.alt = true;
    else if (part === 'shift') chord.shift = true;
    else {
      if (chord.key) throw new Error(`Shortcut "${text}" has more than one key`);
      chord.key = KEY_ALIASES[part] ?? part;
    }
  }
  if (!chord.key) throw new Error(`Shortcut "${text}" has no key`);
  return chord;
}

/** True when a keyboard event matches the chord on the given platform. */
export function matchesShortcut(chord: KeyChord, event: KeyEventLike, platform: Platform): boolean {
  const wantMeta = platform === 'mac' && chord.mod;
  const wantCtrl = chord.ctrl || (platform !== 'mac' && chord.mod);
  return (
    event.key.toLowerCase() === chord.key &&
    event.metaKey === wantMeta &&
    event.ctrlKey === wantCtrl &&
    event.altKey === chord.alt &&
    event.shiftKey === chord.shift
  );
}

const MAC_KEY_LABELS: Record<string, string> = {
  enter: '↩',
  escape: '⎋',
  backspace: '⌫',
  delete: '⌦',
  tab: '⇥',
  arrowleft: '←',
  arrowright: '→',
  arrowup: '↑',
  arrowdown: '↓',
  ' ': 'Space',
};

const WIN_KEY_LABELS: Record<string, string> = {
  escape: 'Esc',
  arrowleft: 'Left',
  arrowright: 'Right',
  arrowup: 'Up',
  arrowdown: 'Down',
  ' ': 'Space',
  delete: 'Del',
};

function capitalize(key: string): string {
  return key.length === 1 ? key.toUpperCase() : key.charAt(0).toUpperCase() + key.slice(1);
}

/** Display text for menus and tooltips: "⇧⌘S" on macOS, "Ctrl+Shift+S" on Windows. */
export function formatShortcut(chord: KeyChord, platform: Platform): string {
  if (platform === 'mac') {
    return (
      (chord.ctrl ? '⌃' : '') +
      (chord.alt ? '⌥' : '') +
      (chord.shift ? '⇧' : '') +
      (chord.mod ? '⌘' : '') +
      (MAC_KEY_LABELS[chord.key] ?? capitalize(chord.key))
    );
  }
  const parts: string[] = [];
  if (chord.ctrl || chord.mod) parts.push('Ctrl');
  if (chord.alt) parts.push('Alt');
  if (chord.shift) parts.push('Shift');
  parts.push(WIN_KEY_LABELS[chord.key] ?? capitalize(chord.key));
  return parts.join('+');
}

/** Electron menu accelerator string, e.g. "CmdOrCtrl+Shift+S". */
export function toAccelerator(chord: KeyChord): string {
  const parts: string[] = [];
  if (chord.mod) parts.push('CmdOrCtrl');
  if (chord.ctrl) parts.push('Ctrl');
  if (chord.alt) parts.push('Alt');
  if (chord.shift) parts.push('Shift');
  const key = chord.key === ' ' ? 'Space' : chord.key.replace(/^arrow/, '');
  parts.push(capitalize(key));
  return parts.join('+');
}
