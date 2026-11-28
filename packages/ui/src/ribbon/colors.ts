/** Colour helpers and Workdeck's default palettes for the colour picker. */

export interface NamedColor {
  name: string;
  value: string;
}

/** Workdeck's default theme colours (our own palette). Apps pass the document theme. */
export const DEFAULT_THEME_COLORS: NamedColor[] = [
  { name: 'White', value: '#FFFFFF' },
  { name: 'Black', value: '#000000' },
  { name: 'Stone', value: '#E8E6E1' },
  { name: 'Slate', value: '#2F3E4E' },
  { name: 'Blue', value: '#2B6CB0' },
  { name: 'Orange', value: '#D9622B' },
  { name: 'Gray', value: '#8C8C8C' },
  { name: 'Gold', value: '#E0A800' },
  { name: 'Teal', value: '#2A9D8F' },
  { name: 'Green', value: '#6A994E' },
];

export const STANDARD_COLORS: NamedColor[] = [
  { name: 'Dark Red', value: '#B71C1C' },
  { name: 'Red', value: '#E53935' },
  { name: 'Orange', value: '#FB8C00' },
  { name: 'Yellow', value: '#FDD835' },
  { name: 'Light Green', value: '#7CB342' },
  { name: 'Green', value: '#2E7D32' },
  { name: 'Light Blue', value: '#039BE5' },
  { name: 'Blue', value: '#1565C0' },
  { name: 'Dark Blue', value: '#0D2C6C' },
  { name: 'Purple', value: '#6A1B9A' },
];

function parseHex(hex: string): [number, number, number] {
  const h = hex.replace('#', '');
  const full = h.length === 3 ? [...h].map((c) => c + c).join('') : h;
  const n = parseInt(full, 16);
  return [(n >> 16) & 255, (n >> 8) & 255, n & 255];
}

function toHex([r, g, b]: [number, number, number]): string {
  return `#${[r, g, b]
    .map((v) => Math.round(v).toString(16).padStart(2, '0'))
    .join('')
    .toUpperCase()}`;
}

/** Mixes `hex` toward white (amount > 0) or black (amount < 0); amount in -1..1. */
export function mixColor(hex: string, amount: number): string {
  const rgb = parseHex(hex);
  const target = amount >= 0 ? 255 : 0;
  const t = Math.abs(amount);
  return toHex(rgb.map((v) => v + (target - v) * t) as [number, number, number]);
}

function luminance(hex: string): number {
  const [r, g, b] = parseHex(hex);
  return (0.299 * r + 0.587 * g + 0.114 * b) / 255;
}

/**
 * Theme grid: the base row plus five variations per column. Light colours get darker
 * variations and dark colours lighter ones, so every cell is distinguishable.
 */
export function themeColorGrid(theme: NamedColor[]): NamedColor[][] {
  const rows: NamedColor[][] = [theme];
  const steps = [0.8, 0.6, 0.4, -0.25, -0.5];
  for (let s = 0; s < steps.length; s++) {
    rows.push(
      theme.map((c) => {
        const l = luminance(c.value);
        let amount = steps[s] ?? 0;
        if (l > 0.85) amount = -([0.05, 0.15, 0.25, 0.35, 0.5][s] ?? 0);
        else if (l < 0.15) amount = [0.5, 0.35, 0.25, 0.15, 0.05][s] ?? 0;
        const pct = Math.round(Math.abs(amount) * 100);
        return {
          name: `${c.name}, ${amount > 0 ? 'lighter' : 'darker'} ${pct}%`,
          value: mixColor(c.value, amount),
        };
      }),
    );
  }
  return rows;
}
