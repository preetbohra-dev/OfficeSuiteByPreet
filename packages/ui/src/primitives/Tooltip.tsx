import {
  cloneElement,
  isValidElement,
  useEffect,
  useId,
  useRef,
  useState,
  type CSSProperties,
  type ReactElement,
  type ReactNode,
} from 'react';
import { createPortal } from 'react-dom';

export interface TooltipProps {
  /** Bold first line, usually the command label. */
  title: ReactNode;
  /** Shown after the title in parentheses, e.g. "Ctrl+B". */
  shortcut?: string;
  /** Longer "super tooltip" text explaining what the command does. */
  description?: ReactNode;
  /** Delay before showing, in ms. */
  delay?: number;
  children: ReactNode;
}

/**
 * Rich tooltip: label + shortcut + description. Shows on hover and keyboard focus,
 * hides on Escape or pointer-down, and is linked through aria-describedby.
 */
export function Tooltip({ title, shortcut, description, delay = 500, children }: TooltipProps) {
  const id = useId();
  const anchorRef = useRef<HTMLSpanElement>(null);
  const timer = useRef<ReturnType<typeof setTimeout> | undefined>(undefined);
  const [style, setStyle] = useState<CSSProperties | null>(null);

  const show = () => {
    clearTimeout(timer.current);
    timer.current = setTimeout(() => {
      const r = anchorRef.current?.getBoundingClientRect();
      if (!r) return;
      setStyle({ top: r.bottom + 6, left: Math.max(4, r.left) });
    }, delay);
  };
  const hide = () => {
    clearTimeout(timer.current);
    setStyle(null);
  };

  useEffect(() => () => clearTimeout(timer.current), []);

  useEffect(() => {
    if (!style) return;
    const onKey = (event: KeyboardEvent) => event.key === 'Escape' && hide();
    window.addEventListener('keydown', onKey, true);
    return () => window.removeEventListener('keydown', onKey, true);
  }, [style]);

  const child = isValidElement(children)
    ? cloneElement(children as ReactElement<{ 'aria-describedby'?: string }>, {
        'aria-describedby': description ? id : undefined,
      })
    : children;

  return (
    <span
      ref={anchorRef}
      className="wd-tooltip-anchor"
      onMouseEnter={show}
      onMouseLeave={hide}
      onFocus={show}
      onBlur={hide}
      onPointerDown={hide}
    >
      {child}
      {style &&
        createPortal(
          <div role="tooltip" id={id} className="wd-tooltip" style={style}>
            <div className="wd-tooltip-title">
              {title}
              {shortcut && <span className="wd-tooltip-shortcut"> ({shortcut})</span>}
            </div>
            {description && <div className="wd-tooltip-desc">{description}</div>}
          </div>,
          document.body,
        )}
      {/* Keeps the description reachable for screen readers while the tooltip is hidden. */}
      {description && !style && (
        <span id={id} hidden>
          {description}
        </span>
      )}
    </span>
  );
}
