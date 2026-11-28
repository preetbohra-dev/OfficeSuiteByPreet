import type { ReactNode } from 'react';
import { geometryPath } from '../render/paths';

/* Slides-specific line icons on the same 20×20 grid as @workdeck/ui's. */

function svg(size: number, children: ReactNode) {
  return (
    <svg
      className="wd-icon"
      width={size}
      height={size}
      viewBox="0 0 20 20"
      fill="none"
      stroke="currentColor"
      strokeWidth={size >= 28 ? 1.1 : 1.4}
      strokeLinecap="round"
      strokeLinejoin="round"
      aria-hidden="true"
      focusable="false"
    >
      {children}
    </svg>
  );
}

const GLYPHS: Record<string, ReactNode> = {
  newSlide: (
    <>
      <rect x="2.5" y="4" width="12" height="9" rx="1" />
      <path d="M15.5 13v5M13 15.5h5" />
    </>
  ),
  layout: (
    <>
      <rect x="2.5" y="3.5" width="15" height="13" rx="1" />
      <path d="M2.5 7.5h15M10 7.5v9" />
    </>
  ),
  reset: <path d="M4 8a6 6 0 1 1 1.5 6M4 4v4h4" />,
  duplicate: (
    <>
      <rect x="6" y="6" width="11" height="8" rx="1" />
      <path d="M3 11V4h11" />
    </>
  ),
  deleteSlide: (
    <>
      <rect x="2.5" y="4" width="12" height="9" rx="1" />
      <path d="m14 14 4 4M18 14l-4 4" />
    </>
  ),
  hide: (
    <>
      <rect x="2.5" y="4" width="15" height="11" rx="1" />
      <path d="M3 17 17 3" />
    </>
  ),
  arrange: (
    <>
      <rect x="2.5" y="2.5" width="9" height="9" />
      <rect x="8.5" y="8.5" width="9" height="9" fill="currentColor" fillOpacity="0.25" />
    </>
  ),
  forward: (
    <>
      <rect x="2.5" y="2.5" width="9" height="9" />
      <rect x="7.5" y="7.5" width="10" height="10" fill="currentColor" fillOpacity="0.35" />
    </>
  ),
  backward: (
    <>
      <rect x="7.5" y="7.5" width="10" height="10" />
      <rect x="2.5" y="2.5" width="9" height="9" fill="currentColor" fillOpacity="0.35" />
    </>
  ),
  group: (
    <>
      <rect x="2.5" y="2.5" width="15" height="15" strokeDasharray="2 2" />
      <rect x="5" y="5" width="5" height="5" />
      <circle cx="13" cy="13" r="2.5" />
    </>
  ),
  ungroup: (
    <>
      <rect x="3" y="3" width="6" height="6" />
      <circle cx="14" cy="14" r="3" />
    </>
  ),
  align: <path d="M3 3v14M6 6h9M6 10h5M6 14h11" />,
  quickStyles: (
    <>
      <rect x="2.5" y="3" width="6" height="6" rx="1" fill="currentColor" fillOpacity="0.3" />
      <rect x="11.5" y="3" width="6" height="6" rx="1" />
      <rect x="2.5" y="11" width="6" height="6" rx="1" />
      <rect x="11.5" y="11" width="6" height="6" rx="1" fill="currentColor" fillOpacity="0.6" />
    </>
  ),
  fill: <path d="m4 10 6-6 6 6-6 6zM16 13c0 1.5 1 2.5 1 3.5a1 1 0 0 1-2 0c0-1 1-2 1-3.5z" />,
  outline: <rect x="3.5" y="3.5" width="13" height="13" rx="1" strokeWidth="2.2" />,
  theme: (
    <>
      <rect x="2.5" y="3.5" width="15" height="13" rx="1" />
      <path d="M5 13h4M5 7h10" />
      <circle cx="14" cy="12" r="2" fill="currentColor" />
    </>
  ),
  slideSize: (
    <>
      <rect x="2.5" y="5" width="15" height="9" rx="1" />
      <path d="M6 16.5h8" />
    </>
  ),
  background: (
    <>
      <rect x="2.5" y="3.5" width="15" height="13" rx="1" fill="currentColor" fillOpacity="0.2" />
    </>
  ),
  transition: (
    <>
      <rect x="2.5" y="5" width="8" height="10" rx="1" />
      <rect x="9.5" y="5" width="8" height="10" rx="1" fill="currentColor" fillOpacity="0.25" />
    </>
  ),
  animation: (
    <>
      <path d="M3 15h3M3 11h5M3 7h3" />
      <path d="m11 4 1.5 3.5L16 8l-2.6 2.4L14 14l-3-1.8L8 14l.6-3.6L6 8l3.5-.5z" />
    </>
  ),
  play: <path d="M6 4v12l10-6z" />,
  playCurrent: (
    <>
      <rect x="2.5" y="3.5" width="15" height="13" rx="1" />
      <path d="M8 7v6l5-3z" />
    </>
  ),
  presenter: (
    <>
      <rect x="2.5" y="3" width="10" height="8" rx="1" />
      <rect x="13.5" y="3" width="4" height="3" />
      <path d="M2.5 14h15M2.5 17h10" />
    </>
  ),
  sorter: (
    <>
      <rect x="2.5" y="3" width="6" height="5" />
      <rect x="11.5" y="3" width="6" height="5" />
      <rect x="2.5" y="11" width="6" height="5" />
      <rect x="11.5" y="11" width="6" height="5" />
    </>
  ),
  normal: (
    <>
      <rect x="2.5" y="3" width="4" height="3" />
      <rect x="2.5" y="8" width="4" height="3" />
      <rect x="8.5" y="3" width="9" height="9" />
      <path d="M8.5 15h9" />
    </>
  ),
  notesPage: (
    <>
      <rect x="4" y="2.5" width="12" height="15" rx="1" />
      <rect x="6" y="4.5" width="8" height="5" />
      <path d="M6 12h8M6 14.5h6" />
    </>
  ),
  notes: <path d="M4 4h12v9l-4 4H4zM12 17v-4h4M7 8h6M7 11h4" />,
  fit: <path d="M3 7V3h4M13 3h4v4M17 13v4h-4M7 17H3v-4" />,
  effectOptions: (
    <>
      <rect x="2.5" y="4" width="15" height="12" rx="1" />
      <path d="m7 10 6 0M10 7l3 3-3 3" />
    </>
  ),
  applyAll: (
    <>
      <rect x="2.5" y="3" width="7" height="5" />
      <rect x="10.5" y="3" width="7" height="5" />
      <rect x="2.5" y="12" width="7" height="5" />
      <path d="m12 14.5 1.5 1.5 3-3" />
    </>
  ),
  timer: (
    <>
      <circle cx="10" cy="11" r="6" />
      <path d="M10 8v3l2 1.5M8 2.5h4" />
    </>
  ),
  earlier: <path d="M10 16V4M5 9l5-5 5 5" />,
  later: <path d="M10 4v12M5 11l5 5 5-5" />,
  remove: <path d="m5 5 10 10M15 5 5 15" />,
};

export type SlidesIconName = keyof typeof GLYPHS;

export function slidesIcon(name: string, size = 20): ReactNode {
  return svg(size, GLYPHS[name]);
}

/** Small drawing of a preset shape, for galleries. */
export function geometryIcon(geometry: string, size = 20, arrow = false): ReactNode {
  return (
    <svg width={size} height={size} viewBox="-2 -2 24 24" aria-hidden="true" focusable="false">
      <path
        d={geometryPath(geometry, 20, geometry === 'line' ? 20 : 16, {})}
        transform={geometry === 'line' ? undefined : 'translate(0 2)'}
        fill={geometry === 'line' ? 'none' : 'currentColor'}
        fillOpacity={0.25}
        stroke="currentColor"
        strokeWidth={1.4}
        markerEnd={arrow ? 'url(#wd-sl-icon-arrow)' : undefined}
      />
      {arrow && (
        <defs>
          <marker
            id="wd-sl-icon-arrow"
            viewBox="0 0 10 10"
            refX="8"
            refY="5"
            markerWidth="5"
            markerHeight="5"
            orient="auto"
          >
            <path d="M0 0L10 5L0 10Z" fill="currentColor" />
          </marker>
        </defs>
      )}
    </svg>
  );
}
