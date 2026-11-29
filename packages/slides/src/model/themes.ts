import type { ColorValue, Theme, ThemeColorSlot } from './types';

/*
 * Workdeck's own themes. Background is `lt1` (bg1) and text `dk1` (tx1), as in the
 * master's colour map, so dark themes store their dark background in `lt1`.
 */
export const THEMES: Theme[] = [
  {
    id: 'paper',
    name: 'Paper',
    colors: {
      dk1: '#1F2328',
      lt1: '#FFFFFF',
      dk2: '#2F4858',
      lt2: '#EEF1F4',
      accent1: '#2E6FB7',
      accent2: '#E0803A',
      accent3: '#7A8794',
      accent4: '#E9B730',
      accent5: '#3FA7A0',
      accent6: '#7B5EA7',
      hlink: '#2462A8',
      folHlink: '#6C4E99',
    },
    majorFont: 'Segoe UI Semibold',
    minorFont: 'Segoe UI',
  },
  {
    id: 'slate',
    name: 'Slate',
    colors: {
      dk1: '#F2F4F7',
      lt1: '#1E242C',
      dk2: '#C9D3DE',
      lt2: '#2B333D',
      accent1: '#5DA9E9',
      accent2: '#F29E4C',
      accent3: '#9AA5B1',
      accent4: '#F1C453',
      accent5: '#58C4A5',
      accent6: '#C38FE8',
      hlink: '#7CC0F2',
      folHlink: '#C9A6EE',
    },
    majorFont: 'Trebuchet MS',
    minorFont: 'Segoe UI',
  },
  {
    id: 'meadow',
    name: 'Meadow',
    colors: {
      dk1: '#22301F',
      lt1: '#FAFBF5',
      dk2: '#3B5A2E',
      lt2: '#E6EDD9',
      accent1: '#5C9A3C',
      accent2: '#D2A23A',
      accent3: '#3F8F8A',
      accent4: '#B5643C',
      accent5: '#8CB86B',
      accent6: '#6F7F4F',
      hlink: '#3D7A2A',
      folHlink: '#6F5A2E',
    },
    majorFont: 'Georgia',
    minorFont: 'Verdana',
  },
  {
    id: 'ember',
    name: 'Ember',
    colors: {
      dk1: '#2B1A14',
      lt1: '#FFF8F1',
      dk2: '#7A2E12',
      lt2: '#F7E3D3',
      accent1: '#D9502A',
      accent2: '#F0A030',
      accent3: '#8C3B5E',
      accent4: '#C9873F',
      accent5: '#E7684E',
      accent6: '#5E4B3C',
      hlink: '#B23C17',
      folHlink: '#7D3F5A',
    },
    majorFont: 'Cambria',
    minorFont: 'Calibri',
  },
  {
    id: 'tide',
    name: 'Tide',
    colors: {
      dk1: '#0F2433',
      lt1: '#F4FAFC',
      dk2: '#0D4B66',
      lt2: '#D9ECF2',
      accent1: '#137C9C',
      accent2: '#3BB6B0',
      accent3: '#F07C5B',
      accent4: '#F5C04A',
      accent5: '#5A8FD8',
      accent6: '#7DA34E',
      hlink: '#0E6D8C',
      folHlink: '#4C6A9E',
    },
    majorFont: 'Arial',
    minorFont: 'Arial',
  },
  {
    id: 'dusk',
    name: 'Dusk',
    colors: {
      dk1: '#F5F0FA',
      lt1: '#221B33',
      dk2: '#D8CCEA',
      lt2: '#30274A',
      accent1: '#A37BE0',
      accent2: '#F27BA0',
      accent3: '#6FC3DF',
      accent4: '#F3C96B',
      accent5: '#7DD3A8',
      accent6: '#E58F5C',
      hlink: '#B79CF0',
      folHlink: '#E1A0C8',
    },
    majorFont: 'Palatino Linotype',
    minorFont: 'Segoe UI',
  },
];

export const DEFAULT_THEME = THEMES[0]!;

const ALIASES: Record<string, ThemeColorSlot> = {
  tx1: 'dk1',
  bg1: 'lt1',
  tx2: 'dk2',
  bg2: 'lt2',
  dk1: 'dk1',
  lt1: 'lt1',
  dk2: 'dk2',
  lt2: 'lt2',
};

/** Resolves a model colour (hex or theme slot) to a CSS hex colour. */
/** Lightens a hex colour towards white (amount 0..1 of the colour kept). */
export function tint(hex: string, amount: number): string {
  const n = parseInt(hex.slice(1), 16);
  const ch = (shift: number) =>
    Math.round(((n >> shift) & 255) * amount + 255 * (1 - amount))
      .toString(16)
      .padStart(2, '0');
  return `#${ch(16)}${ch(8)}${ch(0)}`;
}

export function resolveColor(theme: Theme, color: ColorValue | null | undefined): string {
  if (!color) return 'transparent';
  if (color.startsWith('#')) return color;
  const slot = (ALIASES[color] ?? color) as ThemeColorSlot;
  return theme.colors[slot] ?? '#000000';
}

export const THEME_SLOTS: ThemeColorSlot[] = [
  'lt1',
  'dk1',
  'lt2',
  'dk2',
  'accent1',
  'accent2',
  'accent3',
  'accent4',
  'accent5',
  'accent6',
];
