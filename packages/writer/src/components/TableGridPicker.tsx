import { useState } from 'react';

export interface TableGridPickerProps {
  rows?: number;
  cols?: number;
  onPick(rows: number, cols: number): void;
}

/** Word's Insert Table grid: hover to size, click to insert. Arrow keys and Enter work too. */
export function TableGridPicker({ rows = 8, cols = 10, onPick }: TableGridPickerProps) {
  const [size, setSize] = useState({ r: 1, c: 1 });
  return (
    <div className="wd-table-grid">
      <div className="wd-table-grid-label" aria-live="polite">
        {size.c}×{size.r} Table
      </div>
      <div
        className="wd-table-grid-cells"
        role="grid"
        aria-label="Table size"
        tabIndex={0}
        style={{ gridTemplateColumns: `repeat(${cols}, 16px)` }}
        onKeyDown={(e) => {
          const move: Record<string, [number, number]> = {
            ArrowRight: [0, 1],
            ArrowLeft: [0, -1],
            ArrowDown: [1, 0],
            ArrowUp: [-1, 0],
          };
          const d = move[e.key];
          if (d) {
            e.preventDefault();
            e.stopPropagation();
            setSize((s) => ({
              r: Math.min(rows, Math.max(1, s.r + d[0])),
              c: Math.min(cols, Math.max(1, s.c + d[1])),
            }));
          } else if (e.key === 'Enter') {
            e.preventDefault();
            onPick(size.r, size.c);
          }
        }}
      >
        {Array.from({ length: rows * cols }, (_, i) => {
          const r = Math.floor(i / cols) + 1;
          const c = (i % cols) + 1;
          const on = r <= size.r && c <= size.c;
          return (
            <button
              key={i}
              type="button"
              tabIndex={-1}
              aria-label={`${c} by ${r} table`}
              className={on ? 'wd-table-grid-cell is-on' : 'wd-table-grid-cell'}
              onMouseEnter={() => setSize({ r, c })}
              onClick={() => onPick(r, c)}
            />
          );
        })}
      </div>
    </div>
  );
}
