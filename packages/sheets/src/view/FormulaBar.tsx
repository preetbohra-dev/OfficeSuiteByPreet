import { useEffect, useState, type KeyboardEvent } from 'react';
import type { SheetController } from '../app/controller';
import { formatRange, rangeArea } from '../model/address';
import { FormulaInput } from './FormulaInput';

export interface FormulaBarProps {
  ctrl: SheetController;
  onError(message: string): void;
  onInsertFunction(): void;
  /** Returns focus to the grid. */
  focusGrid(): void;
}

/** Name Box, Cancel/Enter/fx buttons and the formula editor. */
export function FormulaBar({ ctrl, onError, onInsertFunction, focusGrid }: FormulaBarProps) {
  const { active } = ctrl.sel;
  const range = ctrl.activeRange;
  const name =
    rangeArea(range) > 1 && !ctrl.edit
      ? formatRange(range)
      : formatRange({ top: active.row, left: active.col, bottom: active.row, right: active.col });
  const [box, setBox] = useState(name);
  const [focused, setFocused] = useState(false);
  useEffect(() => {
    if (!focused) setBox(name);
  }, [name, focused]);
  const idle = ctrl.doc.getEditText(ctrl.sheet, active.row, active.col);

  const onKey = (e: KeyboardEvent<HTMLTextAreaElement>): boolean => {
    const edit = ctrl.edit;
    if (!edit) return false;
    if (e.key === 'Escape') {
      ctrl.cancelEdit();
      focusGrid();
      return true;
    }
    if (e.key === 'Enter' && e.altKey) {
      ctrl.setEditText(
        edit.text.slice(0, edit.caret) + '\n' + edit.text.slice(edit.caret),
        edit.caret + 1,
      );
      return true;
    }
    if (e.key === 'Enter' || e.key === 'Tab') {
      const mod = e.ctrlKey || e.metaKey;
      const err = ctrl.commitEdit(
        e.key === 'Tab'
          ? e.shiftKey
            ? 'left'
            : 'right'
          : mod
            ? 'none'
            : e.shiftKey
              ? 'up'
              : 'down',
        mod,
      );
      if (err) onError(err);
      else focusGrid();
      return true;
    }
    if (e.key === 'F4') {
      ctrl.toggleAbsoluteRef();
      return true;
    }
    return false;
  };

  return (
    <div className="ws-formula-bar">
      <input
        className="ws-namebox"
        aria-label="Name Box"
        value={box}
        onFocus={(e) => {
          setFocused(true);
          e.currentTarget.select();
        }}
        onBlur={() => setFocused(false)}
        onChange={(e) => setBox(e.target.value)}
        onKeyDown={(e) => {
          if (e.key === 'Enter') {
            e.preventDefault();
            const text = box.trim();
            if (ctrl.goTo(text)) focusGrid();
            else if (/^[A-Za-z_][\w.]*$/.test(text)) {
              // Typing a new name defines it for the selection, like Excel.
              const err = ctrl.doc.defineName(
                text,
                `${quote(ctrl.sheet.name)}!${formatRange(ctrl.activeRange, true)}`,
              );
              if (err) onError(err);
              else focusGrid();
            } else onError('Reference isn’t valid.');
          } else if (e.key === 'Escape') {
            setBox(name);
            focusGrid();
          }
        }}
        list="ws-names"
      />
      <datalist id="ws-names">
        {[...ctrl.doc.names.values()].map((n) => (
          <option key={n.name} value={n.name} />
        ))}
      </datalist>
      <div className="ws-fbar-buttons">
        <button
          type="button"
          aria-label="Cancel"
          title="Cancel"
          disabled={!ctrl.edit}
          onMouseDown={(e) => e.preventDefault()}
          onClick={() => {
            ctrl.cancelEdit();
            focusGrid();
          }}
        >
          ✕
        </button>
        <button
          type="button"
          aria-label="Enter"
          title="Enter"
          disabled={!ctrl.edit}
          onMouseDown={(e) => e.preventDefault()}
          onClick={() => {
            const err = ctrl.commitEdit('none');
            if (err) onError(err);
            else focusGrid();
          }}
        >
          ✓
        </button>
        <button
          type="button"
          aria-label="Insert Function"
          title="Insert Function"
          className="ws-fx"
          onClick={onInsertFunction}
        >
          <i>fx</i>
        </button>
      </div>
      <FormulaInput
        ctrl={ctrl}
        source="bar"
        ariaLabel="Formula Bar"
        className="ws-formula-input"
        idleText={idle}
        onKey={onKey}
        onFocus={() => {
          if (ctrl.edit && ctrl.edit.source !== 'bar') {
            ctrl.edit = { ...ctrl.edit, source: 'bar' };
            ctrl.emit();
          }
        }}
      />
    </div>
  );
}

function quote(name: string): string {
  return /^[A-Za-z_][\w.]*$/.test(name) && !/^[A-Za-z]{1,3}\d+$/.test(name)
    ? name
    : `'${name.replace(/'/g, "''")}'`;
}
