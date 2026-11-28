import {
  useEffect,
  useId,
  useRef,
  useState,
  type InputHTMLAttributes,
  type ReactNode,
  type SelectHTMLAttributes,
} from 'react';
import { Icon } from '../icons';
import { clamp, cx } from '../util';
import { Popover } from './Popover';

export interface CheckboxProps extends Omit<InputHTMLAttributes<HTMLInputElement>, 'onChange'> {
  label: ReactNode;
  checked: boolean;
  onChange(checked: boolean): void;
}

export function Checkbox({
  label,
  checked,
  onChange,
  className,
  disabled,
  ...rest
}: CheckboxProps) {
  return (
    <label className={cx('wd-checkbox', disabled && 'is-disabled', className)}>
      <input
        type="checkbox"
        checked={checked}
        disabled={disabled}
        onChange={(e) => onChange(e.target.checked)}
        {...rest}
      />
      <span>{label}</span>
    </label>
  );
}

export interface SelectOption {
  value: string;
  label: string;
  disabled?: boolean;
}

export interface SelectProps extends Omit<SelectHTMLAttributes<HTMLSelectElement>, 'onChange'> {
  label?: ReactNode;
  value: string;
  options: SelectOption[];
  onChange(value: string): void;
}

/** Native select for dialogs: fully accessible and keyboard-friendly by default. */
export function Select({ label, value, options, onChange, className, id, ...rest }: SelectProps) {
  const autoId = useId();
  const selectId = id ?? autoId;
  return (
    <div className={cx('wd-field', className)}>
      {label && (
        <label className="wd-field-label" htmlFor={selectId}>
          {label}
        </label>
      )}
      <select
        id={selectId}
        className="wd-select"
        value={value}
        onChange={(e) => onChange(e.target.value)}
        {...rest}
      >
        {options.map((o) => (
          <option key={o.value} value={o.value} disabled={o.disabled}>
            {o.label}
          </option>
        ))}
      </select>
    </div>
  );
}

export interface NumberFieldProps {
  label?: ReactNode;
  value: number;
  onChange(value: number): void;
  min?: number;
  max?: number;
  step?: number;
  /** Decimal places kept on commit. */
  precision?: number;
  /** Shown after the number, e.g. "pt" or "%". Typed units are ignored when parsing. */
  unit?: string;
  disabled?: boolean;
  id?: string;
  className?: string;
  'aria-label'?: string;
}

/** Spin field: type a value (committed on Enter/blur), arrow keys or the spin buttons step. */
export function NumberField({
  label,
  value,
  onChange,
  min = -Infinity,
  max = Infinity,
  step = 1,
  precision = 2,
  unit,
  disabled,
  id,
  className,
  'aria-label': ariaLabel,
}: NumberFieldProps) {
  const autoId = useId();
  const inputId = id ?? autoId;
  const format = (n: number) => `${+n.toFixed(precision)}${unit ? ` ${unit}` : ''}`;
  const [text, setText] = useState(format(value));
  const focused = useRef(false);

  useEffect(() => {
    if (!focused.current) setText(format(value));
  }, [value, unit, precision]);

  const commit = (n: number) => {
    const next = clamp(+n.toFixed(precision), min, max);
    setText(format(next));
    if (next !== value) onChange(next);
  };
  const commitText = () => {
    const parsed = parseFloat(text.replace(',', '.'));
    if (Number.isFinite(parsed)) commit(parsed);
    else setText(format(value));
  };

  return (
    <div className={cx('wd-field', className)}>
      {label && (
        <label className="wd-field-label" htmlFor={inputId}>
          {label}
        </label>
      )}
      <div className="wd-number">
        <input
          id={inputId}
          className="wd-input"
          role="spinbutton"
          aria-label={ariaLabel}
          aria-valuenow={value}
          aria-valuemin={Number.isFinite(min) ? min : undefined}
          aria-valuemax={Number.isFinite(max) ? max : undefined}
          aria-valuetext={format(value)}
          disabled={disabled}
          value={text}
          onFocus={() => (focused.current = true)}
          onBlur={() => {
            focused.current = false;
            commitText();
          }}
          onChange={(e) => setText(e.target.value)}
          onKeyDown={(e) => {
            if (e.key === 'ArrowUp' || e.key === 'ArrowDown') {
              e.preventDefault();
              commit(value + (e.key === 'ArrowUp' ? step : -step));
            } else if (e.key === 'Enter') {
              commitText();
            }
          }}
        />
        <div className="wd-number-spin">
          <button
            type="button"
            tabIndex={-1}
            aria-label="Increase"
            disabled={disabled || value >= max}
            onClick={() => commit(value + step)}
          >
            <Icon name="chevronUp" size={10} />
          </button>
          <button
            type="button"
            tabIndex={-1}
            aria-label="Decrease"
            disabled={disabled || value <= min}
            onClick={() => commit(value - step)}
          >
            <Icon name="chevronDown" size={10} />
          </button>
        </div>
      </div>
    </div>
  );
}

export interface ComboBoxProps {
  value: string;
  options: string[];
  /** Called with the typed text on Enter/blur, or the picked option. */
  onChange(value: string): void;
  'aria-label': string;
  /** False makes it a pick-only dropdown (typing still jumps to a match). */
  editable?: boolean;
  width?: number;
  disabled?: boolean;
  /** Custom option rendering, e.g. a font name in its own face. */
  renderOption?(option: string): ReactNode;
  className?: string;
  /** Forwarded to the input, e.g. a KeyTip target id. */
  inputProps?: Record<string, string | undefined>;
}

/** Editable combo box (font name, font size) following the ARIA combobox pattern. */
export function ComboBox({
  value,
  options,
  onChange,
  'aria-label': ariaLabel,
  editable = true,
  width = 120,
  disabled,
  renderOption,
  className,
  inputProps,
}: ComboBoxProps) {
  const listId = useId();
  const [text, setText] = useState(value);
  const [open, setOpen] = useState(false);
  const [active, setActive] = useState(-1);
  const [wrap, setWrap] = useState<HTMLDivElement | null>(null);
  const inputRef = useRef<HTMLInputElement>(null);
  const focused = useRef(false);

  useEffect(() => {
    if (!focused.current) setText(value);
  }, [value]);

  const pick = (option: string) => {
    setText(option);
    setOpen(false);
    if (option !== value) onChange(option);
  };
  const commitText = () => {
    const trimmed = text.trim();
    if (!trimmed) setText(value);
    else if (editable) {
      if (trimmed !== value) onChange(trimmed);
    } else {
      const match = options.find((o) => o.toLowerCase() === trimmed.toLowerCase());
      if (match) pick(match);
      else setText(value);
    }
  };
  const openAt = (index: number) => {
    setOpen(true);
    setActive(index);
  };

  return (
    <div
      ref={setWrap}
      className={cx('wd-combo', disabled && 'is-disabled', className)}
      style={{ width }}
    >
      <input
        ref={inputRef}
        className="wd-combo-input"
        role="combobox"
        aria-label={ariaLabel}
        aria-expanded={open}
        aria-controls={listId}
        aria-autocomplete="list"
        aria-activedescendant={open && active >= 0 ? `${listId}-${active}` : undefined}
        disabled={disabled}
        value={text}
        onFocus={(e) => {
          focused.current = true;
          e.target.select();
        }}
        onBlur={() => {
          focused.current = false;
          if (!open) commitText();
        }}
        onChange={(e) => {
          setText(e.target.value);
          const q = e.target.value.toLowerCase();
          const match = options.findIndex((o) => o.toLowerCase().startsWith(q));
          if (open && match >= 0) setActive(match);
        }}
        onKeyDown={(e) => {
          if (e.key === 'ArrowDown') {
            e.preventDefault();
            if (!open) openAt(Math.max(0, options.indexOf(text)));
            else setActive((a) => Math.min(options.length - 1, a + 1));
          } else if (e.key === 'ArrowUp') {
            e.preventDefault();
            if (open) setActive((a) => Math.max(0, a - 1));
          } else if (e.key === 'Enter') {
            e.preventDefault();
            const option = open ? options[active] : undefined;
            if (option !== undefined) pick(option);
            else commitText();
            setOpen(false);
          } else if (e.key === 'Escape') {
            if (open) {
              e.preventDefault();
              e.stopPropagation();
              setOpen(false);
            } else setText(value);
          }
        }}
        {...inputProps}
      />
      <button
        type="button"
        tabIndex={-1}
        className="wd-combo-toggle"
        aria-label={`${ariaLabel} options`}
        disabled={disabled}
        onClick={() => {
          if (open) setOpen(false);
          else {
            openAt(Math.max(0, options.indexOf(value)));
            inputRef.current?.focus();
          }
        }}
      >
        <Icon name="chevronDown" size={10} />
      </button>
      <Popover
        anchor={wrap}
        open={open}
        onClose={() => setOpen(false)}
        className="wd-combo-popover"
      >
        <div role="listbox" id={listId} aria-label={ariaLabel} className="wd-listbox">
          {options.map((option, i) => (
            <div
              key={option}
              id={`${listId}-${i}`}
              role="option"
              aria-selected={option === value}
              className={cx('wd-option', i === active && 'is-active')}
              onMouseDown={(e) => e.preventDefault()}
              onMouseEnter={() => setActive(i)}
              onClick={() => pick(option)}
            >
              {renderOption ? renderOption(option) : option}
            </div>
          ))}
        </div>
      </Popover>
    </div>
  );
}
