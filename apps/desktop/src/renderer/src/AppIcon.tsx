import type { DocumentKind } from '../../shared/documents';

/** Workdeck's own app glyphs: a page, a grid, a screen and a folded sheet, on the app's colour. */
export function AppIcon({ kind, size = 32 }: { kind: DocumentKind; size?: number }) {
  return (
    <svg
      className={`app-icon app-icon--${kind}`}
      width={size}
      height={size}
      viewBox="0 0 32 32"
      aria-hidden="true"
    >
      <rect x="1" y="1" width="30" height="30" rx="7" className="app-icon__bg" />
      {kind === 'writer' && (
        <g className="app-icon__fg">
          <rect x="8" y="8" width="16" height="2.4" rx="1.2" />
          <rect x="8" y="13" width="16" height="2.4" rx="1.2" />
          <rect x="8" y="18" width="16" height="2.4" rx="1.2" />
          <rect x="8" y="23" width="10" height="2.4" rx="1.2" />
        </g>
      )}
      {kind === 'sheets' && (
        <g className="app-icon__fg">
          <rect x="7" y="8" width="7" height="4.5" rx="1" />
          <rect x="15.5" y="8" width="9.5" height="4.5" rx="1" />
          <rect x="7" y="14" width="7" height="4.5" rx="1" />
          <rect x="15.5" y="14" width="9.5" height="4.5" rx="1" />
          <rect x="7" y="20" width="7" height="4.5" rx="1" />
          <rect x="15.5" y="20" width="9.5" height="4.5" rx="1" />
        </g>
      )}
      {kind === 'pdf' && (
        <g className="app-icon__fg">
          <path d="M9 6h10l5 5v15H9z" />
          <rect x="12" y="15" width="9" height="2" rx="1" className="app-icon__bg" />
          <rect x="12" y="19" width="9" height="2" rx="1" className="app-icon__bg" />
        </g>
      )}
      {kind === 'slides' && (
        <g className="app-icon__fg">
          <rect x="6" y="8" width="20" height="13" rx="2" />
          <rect x="15" y="21" width="2" height="4" />
          <rect x="11" y="24.5" width="10" height="2" rx="1" />
        </g>
      )}
    </svg>
  );
}
