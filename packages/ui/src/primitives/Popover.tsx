import {
  useEffect,
  useLayoutEffect,
  useRef,
  useState,
  type CSSProperties,
  type KeyboardEvent,
  type ReactNode,
} from 'react';
import { createPortal } from 'react-dom';
import { cx } from '../util';

export type PopoverPlacement = 'bottom-start' | 'bottom-end' | 'right-start' | 'top-start';

export type CloseReason = 'escape' | 'outside' | 'select';

export interface PopoverProps {
  anchor: HTMLElement | null;
  open: boolean;
  onClose(reason: CloseReason): void;
  placement?: PopoverPlacement;
  /** Render into document.body (default) or in place, e.g. for nested submenus. */
  portal?: boolean;
  className?: string;
  role?: string;
  id?: string;
  'aria-label'?: string;
  onKeyDown?(event: KeyboardEvent<HTMLDivElement>): void;
  children?: ReactNode;
}

function position(anchor: HTMLElement, placement: PopoverPlacement): CSSProperties {
  const r = anchor.getBoundingClientRect();
  switch (placement) {
    case 'bottom-end':
      return { top: r.bottom + 2, right: Math.max(0, window.innerWidth - r.right) };
    case 'right-start':
      return { top: r.top - 4, left: r.right };
    case 'top-start':
      return { bottom: Math.max(0, window.innerHeight - r.top + 2), left: r.left };
    default:
      return { top: r.bottom + 2, left: r.left };
  }
}

/**
 * Floating surface anchored to an element. Closes on Escape (returning focus to the
 * anchor) and on pointer-down outside both itself and the anchor.
 */
export function Popover({
  anchor,
  open,
  onClose,
  placement = 'bottom-start',
  portal = true,
  className,
  role,
  id,
  'aria-label': ariaLabel,
  onKeyDown,
  children,
}: PopoverProps) {
  const ref = useRef<HTMLDivElement>(null);
  const [style, setStyle] = useState<CSSProperties>({});
  const onCloseRef = useRef(onClose);
  onCloseRef.current = onClose;

  useLayoutEffect(() => {
    if (open && anchor) setStyle(position(anchor, placement));
  }, [open, anchor, placement]);

  useEffect(() => {
    if (!open) return;
    const onPointerDown = (event: PointerEvent | MouseEvent) => {
      const target = event.target as Node | null;
      if (!target) return;
      if (ref.current?.contains(target) || anchor?.contains(target)) return;
      onCloseRef.current('outside');
    };
    document.addEventListener('pointerdown', onPointerDown, true);
    document.addEventListener('mousedown', onPointerDown, true);
    return () => {
      document.removeEventListener('pointerdown', onPointerDown, true);
      document.removeEventListener('mousedown', onPointerDown, true);
    };
  }, [open, anchor]);

  if (!open) return null;

  const node = (
    <div
      ref={ref}
      id={id}
      role={role}
      aria-label={ariaLabel}
      data-wd-popover=""
      className={cx('wd-popover', className)}
      style={style}
      onKeyDown={(event) => {
        onKeyDown?.(event);
        if (event.defaultPrevented) return;
        if (event.key === 'Escape') {
          event.preventDefault();
          event.stopPropagation();
          onClose('escape');
          anchor?.focus();
        }
      }}
    >
      {children}
    </div>
  );
  return portal ? createPortal(node, document.body) : node;
}
