import { useRef, type KeyboardEvent } from 'react';
import { cx } from '../util';
import { DEFAULT_THEME_COLORS, STANDARD_COLORS, themeColorGrid, type NamedColor } from './colors';

export interface ColorPaletteProps {
  value: string | null;
  onPick(color: string | null): void;
  themeColors?: NamedColor[];
  standardColors?: NamedColor[];
  /** Label of the null choice; pass `false` to hide it. */
  automaticLabel?: string | false;
  onMoreColors?(): void;
}

const COLUMNS = 10;

/** Theme colours grid + standard colours row + "More Colors…". Arrow keys move. */
export function ColorPalette({
  value,
  onPick,
  themeColors = DEFAULT_THEME_COLORS,
  standardColors = STANDARD_COLORS,
  automaticLabel = 'Automatic',
  onMoreColors,
}: ColorPaletteProps) {
  const ref = useRef<HTMLDivElement>(null);
  const grid = themeColorGrid(themeColors);

  const onKeyDown = (event: KeyboardEvent) => {
    const swatches = [...(ref.current?.querySelectorAll<HTMLElement>('[data-swatch]') ?? [])];
    const index = swatches.indexOf(document.activeElement as HTMLElement);
    if (index < 0) return;
    const delta: Record<string, number> = {
      ArrowRight: 1,
      ArrowLeft: -1,
      ArrowDown: COLUMNS,
      ArrowUp: -COLUMNS,
    };
    const d = delta[event.key];
    if (d === undefined) return;
    event.preventDefault();
    swatches[Math.min(swatches.length - 1, Math.max(0, index + d))]?.focus();
  };

  const swatch = (c: NamedColor) => (
    <button
      key={c.name + c.value}
      type="button"
      data-swatch=""
      className={cx('wd-swatch', value?.toUpperCase() === c.value && 'is-selected')}
      style={{ background: c.value }}
      aria-label={c.name}
      title={c.name}
      onClick={() => onPick(c.value)}
    />
  );

  return (
    <div ref={ref} className="wd-color-palette" onKeyDown={onKeyDown}>
      {automaticLabel !== false && (
        <button type="button" className="wd-color-auto" onClick={() => onPick(null)}>
          <span className="wd-swatch wd-swatch--auto" aria-hidden="true" />
          {automaticLabel}
        </button>
      )}
      <div className="wd-color-heading">Theme Colors</div>
      <div className="wd-color-grid" role="group" aria-label="Theme Colors">
        {grid.flat().map(swatch)}
      </div>
      <div className="wd-color-heading">Standard Colors</div>
      <div className="wd-color-grid" role="group" aria-label="Standard Colors">
        {standardColors.map(swatch)}
      </div>
      {onMoreColors && (
        <button type="button" className="wd-color-more" onClick={onMoreColors}>
          More Colors…
        </button>
      )}
    </div>
  );
}
