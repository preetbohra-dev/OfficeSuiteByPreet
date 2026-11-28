import type { ReactNode } from 'react';
import { renderIcon, type IconSource } from './icons';
import { Tooltip } from './primitives/Tooltip';
import { clamp, cx } from './util';

export const MIN_ZOOM = 10;
export const MAX_ZOOM = 500;

/**
 * The zoom slider is split at its centre like Office's: the left half covers 10–100%,
 * the right half 100–500%. Positions run 0–100.
 */
export function zoomToSlider(zoom: number): number {
  const z = clamp(zoom, MIN_ZOOM, MAX_ZOOM);
  return z <= 100
    ? ((z - MIN_ZOOM) / (100 - MIN_ZOOM)) * 50
    : 50 + ((z - 100) / (MAX_ZOOM - 100)) * 50;
}

export function sliderToZoom(position: number): number {
  const p = clamp(position, 0, 100);
  const z =
    p <= 50 ? MIN_ZOOM + (p / 50) * (100 - MIN_ZOOM) : 100 + ((p - 50) / 50) * (MAX_ZOOM - 100);
  return Math.round(z);
}

/** Next zoom for the -/+ buttons: 10% steps, snapping to the step grid. */
export function stepZoom(zoom: number, direction: 1 | -1): number {
  const next = direction > 0 ? Math.floor(zoom / 10) * 10 + 10 : Math.ceil(zoom / 10) * 10 - 10;
  return clamp(next, MIN_ZOOM, MAX_ZOOM);
}

export interface ZoomSliderProps {
  value: number;
  onChange(zoom: number): void;
  /** Clicking the percentage, e.g. to open a Zoom dialog. */
  onPercentClick?(): void;
}

export function ZoomSlider({ value, onChange, onPercentClick }: ZoomSliderProps) {
  return (
    <div className="wd-zoom" role="group" aria-label="Zoom">
      <button
        type="button"
        className="wd-zoom-step"
        aria-label="Zoom out"
        disabled={value <= MIN_ZOOM}
        onClick={() => onChange(stepZoom(value, -1))}
      >
        −
      </button>
      <input
        type="range"
        className="wd-zoom-range"
        aria-label="Zoom"
        aria-valuetext={`${value}%`}
        min={0}
        max={100}
        step={0.5}
        value={zoomToSlider(value)}
        onChange={(e) => onChange(sliderToZoom(Number(e.target.value)))}
      />
      <button
        type="button"
        className="wd-zoom-step"
        aria-label="Zoom in"
        disabled={value >= MAX_ZOOM}
        onClick={() => onChange(stepZoom(value, 1))}
      >
        +
      </button>
      <button
        type="button"
        className="wd-zoom-percent"
        aria-label={`Zoom level ${value}%`}
        onClick={onPercentClick}
      >
        {value}%
      </button>
    </div>
  );
}

export interface ViewOption {
  id: string;
  label: string;
  icon: IconSource;
}

export interface ViewSwitcherProps {
  views: ViewOption[];
  value: string;
  onChange(id: string): void;
}

export function ViewSwitcher({ views, value, onChange }: ViewSwitcherProps) {
  return (
    <div className="wd-views" role="radiogroup" aria-label="Views">
      {views.map((view) => (
        <Tooltip key={view.id} title={view.label}>
          <button
            type="button"
            role="radio"
            aria-checked={view.id === value}
            aria-label={view.label}
            className={cx('wd-status-btn', view.id === value && 'is-selected')}
            onClick={() => onChange(view.id)}
          >
            {renderIcon(view.icon, 16)}
          </button>
        </Tooltip>
      ))}
    </div>
  );
}

export interface StatusBarItemProps {
  children: ReactNode;
  /** Makes the item a button, e.g. word count opening a dialog. */
  onClick?(): void;
  title?: string;
}

export function StatusBarItem({ children, onClick, title }: StatusBarItemProps) {
  if (onClick)
    return (
      <button
        type="button"
        className="wd-status-item wd-status-btn"
        title={title}
        onClick={onClick}
      >
        {children}
      </button>
    );
  return (
    <span className="wd-status-item" title={title}>
      {children}
    </span>
  );
}

export interface StatusBarProps {
  /** Left slots: page x of y, word count, language… */
  left?: ReactNode;
  /** Right slots, before the view switcher and zoom. */
  right?: ReactNode;
  views?: ViewSwitcherProps;
  zoom?: ZoomSliderProps;
  className?: string;
}

export function StatusBar({ left, right, views, zoom, className }: StatusBarProps) {
  return (
    <footer className={cx('wd-statusbar', className)} aria-label="Status bar">
      <div className="wd-status-left">{left}</div>
      <div className="wd-status-right">
        {right}
        {views && <ViewSwitcher {...views} />}
        {zoom && <ZoomSlider {...zoom} />}
      </div>
    </footer>
  );
}
