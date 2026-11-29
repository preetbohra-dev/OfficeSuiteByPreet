import { defaultRegistry, type FunctionDef } from '@workdeck/formula';
import {
  forwardRef,
  useEffect,
  useImperativeHandle,
  useLayoutEffect,
  useRef,
  useState,
  type CSSProperties,
  type KeyboardEvent,
  type ReactNode,
} from 'react';
import type { SheetController } from '../app/controller';
import { activeFunction, functionPrefixAt, scanReferences } from '../model/formulaText';

export interface FormulaInputHandle {
  focus(): void;
  element: HTMLTextAreaElement | null;
}

export interface FormulaInputProps {
  ctrl: SheetController;
  source: 'cell' | 'bar';
  className?: string;
  style?: CSSProperties;
  /** Text shown when not editing (formula bar). */
  idleText?: string;
  /** Key handling after autocomplete; return true when handled. */
  onKey(e: KeyboardEvent<HTMLTextAreaElement>): boolean;
  /** Typing while not editing (the grid's focus sink starts an edit). */
  onIdleInput?(text: string): void;
  onFocus?(): void;
  ariaLabel: string;
  children?: ReactNode;
}

function highlighted(text: string): ReactNode[] {
  const refs = scanReferences(text);
  const out: ReactNode[] = [];
  let pos = 0;
  refs.forEach((r, i) => {
    if (r.start > pos) out.push(text.slice(pos, r.start));
    out.push(
      <span key={i} style={{ color: r.color }}>
        {r.text}
      </span>,
    );
    pos = r.end;
  });
  out.push(text.slice(pos) + '​');
  return out;
}

function signature(def: FunctionDef, arg: number): ReactNode {
  const parts: ReactNode[] = [];
  let i = 0;
  for (const a of def.args) {
    const label = a.optional ? `[${a.name}]` : a.name;
    parts.push(
      <span key={i} className={i === arg || (a.repeating && arg >= i) ? 'is-current' : undefined}>
        {label}
      </span>,
    );
    if (a.repeating) parts.push(', …');
    if (i < def.args.length - 1) parts.push(', ');
    i++;
  }
  return (
    <>
      {def.name}(<>{parts}</>)
    </>
  );
}

/**
 * A formula-aware text box: colours references like Excel, offers function autocomplete and
 * shows the argument hint. Used for both the in-cell editor and the formula bar.
 */
export const FormulaInput = forwardRef<FormulaInputHandle, FormulaInputProps>(function FormulaInput(
  {
    ctrl,
    source,
    className,
    style,
    idleText = '',
    onKey,
    onIdleInput,
    onFocus,
    ariaLabel,
    children,
  },
  ref,
) {
  const area = useRef<HTMLTextAreaElement>(null);
  const mirror = useRef<HTMLDivElement>(null);
  const [pick, setPick] = useState(0);
  const edit = ctrl.edit;
  const mine = !!edit && edit.source === source;
  const value = edit ? edit.text : source === 'bar' ? idleText : '';

  useImperativeHandle(ref, () => ({
    focus: () => area.current?.focus({ preventScroll: true }),
    get element() {
      return area.current;
    },
  }));

  // Keep the caret where the controller says (after reference insertion, F4, autocomplete).
  useLayoutEffect(() => {
    const el = area.current;
    if (!el || !edit || !mine) return;
    if (el.value !== edit.text) el.value = edit.text;
    if (document.activeElement === el && el.selectionStart !== edit.caret) {
      el.setSelectionRange(edit.caret, edit.caret);
    }
  });

  const prefix = mine && edit ? functionPrefixAt(edit.text, edit.caret) : undefined;
  const items = prefix ? defaultRegistry.complete(prefix.prefix).slice(0, 10) : [];
  const fn =
    mine && edit && edit.text.startsWith('=') ? activeFunction(edit.text, edit.caret) : undefined;
  const fnDef = fn ? defaultRegistry.get(fn.name) : undefined;
  useEffect(() => setPick(0), [prefix?.prefix]);

  const accept = (def: FunctionDef) => {
    if (!edit || !prefix) return;
    const before = edit.text.slice(0, prefix.start);
    const after = edit.text.slice(edit.caret);
    const insert = def.name + '(';
    ctrl.setEditText(before + insert + after, before.length + insert.length);
  };

  const keyDown = (e: KeyboardEvent<HTMLTextAreaElement>) => {
    if (items.length && mine) {
      if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
        e.preventDefault();
        setPick((p) => (p + (e.key === 'ArrowDown' ? 1 : items.length - 1)) % items.length);
        return;
      }
      if (e.key === 'Tab' && !e.shiftKey) {
        e.preventDefault();
        accept(items[pick]!);
        return;
      }
    }
    if (onKey(e)) e.preventDefault();
  };

  const showText = mine || source === 'bar';
  return (
    <div className={`ws-finput ${className ?? ''}`} style={style}>
      {showText && value.startsWith('=') && (
        <div ref={mirror} className="ws-finput-mirror" aria-hidden="true">
          {highlighted(value)}
        </div>
      )}
      <textarea
        ref={area}
        className={`ws-finput-area${showText && value.startsWith('=') ? ' is-formula' : ''}`}
        aria-label={ariaLabel}
        spellCheck={false}
        autoComplete="off"
        data-ws-editor={source}
        value={showText ? value : ''}
        rows={1}
        onFocus={onFocus}
        onScroll={(e) => {
          if (mirror.current) {
            mirror.current.scrollTop = e.currentTarget.scrollTop;
            mirror.current.scrollLeft = e.currentTarget.scrollLeft;
          }
        }}
        onChange={(e) => {
          const el = e.currentTarget;
          if (!edit) {
            if (source === 'bar') {
              ctrl.beginEdit(el.value, 'edit', 'bar');
              ctrl.setEditText(el.value, el.selectionStart);
            } else onIdleInput?.(el.value);
            return;
          }
          if (edit.source !== source) {
            // The other box took over typing.
            ctrl.edit = { ...edit, source };
          }
          ctrl.setEditText(el.value, el.selectionStart ?? el.value.length);
        }}
        onSelect={(e) => {
          const el = e.currentTarget;
          if (ctrl.edit && mine && el.selectionStart !== ctrl.edit.caret) {
            ctrl.edit = { ...ctrl.edit, caret: el.selectionStart };
            ctrl.emit();
          }
        }}
        onKeyDown={keyDown}
      />
      {mine && items.length > 0 && (
        <ul className="ws-autocomplete" role="listbox" aria-label="Functions">
          {items.map((d, i) => (
            <li
              key={d.name}
              role="option"
              aria-selected={i === pick}
              className={i === pick ? 'is-selected' : undefined}
              onMouseDown={(e) => {
                e.preventDefault();
                accept(d);
              }}
            >
              <span className="ws-autocomplete-name">{d.name}</span>
              {i === pick && <span className="ws-autocomplete-desc">{d.description}</span>}
            </li>
          ))}
        </ul>
      )}
      {mine && !items.length && fnDef && (
        <div className="ws-fhint">{signature(fnDef, fn!.arg)}</div>
      )}
      {children}
    </div>
  );
});
