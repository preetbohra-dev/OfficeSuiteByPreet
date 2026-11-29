import { useEffect, useId, useRef, type ReactNode, type RefObject } from 'react';
import { createPortal } from 'react-dom';
import { cx, focusableWithin } from '../util';
import { Button, IconButton } from './Button';

export interface DialogProps {
  open: boolean;
  title: string;
  /** Escape, Cancel and the close button. */
  onClose(): void;
  /** OK button and Enter inside the dialog's form. Return false to keep it open. */
  onOk?(): void | boolean;
  okLabel?: string;
  cancelLabel?: string;
  okDisabled?: boolean;
  /** Replace the OK/Cancel footer; `null` hides it. */
  footer?: ReactNode | null;
  /** Element to focus on open; defaults to the first focusable control. */
  initialFocus?: RefObject<HTMLElement | null>;
  width?: number;
  className?: string;
  children?: ReactNode;
}

/**
 * Modal dialog: traps Tab focus, closes on Escape, restores focus to the element that
 * opened it, and submits (OK) on Enter.
 */
export function Dialog({
  open,
  title,
  onClose,
  onOk,
  okLabel = 'OK',
  cancelLabel = 'Cancel',
  okDisabled,
  footer,
  initialFocus,
  width,
  className,
  children,
}: DialogProps) {
  const titleId = useId();
  const ref = useRef<HTMLDivElement>(null);

  useEffect(() => {
    if (!open) return;
    const previous = document.activeElement as HTMLElement | null;
    const root = ref.current;
    if (root) {
      const target = initialFocus?.current ?? focusableWithin(root)[0] ?? root;
      target.focus();
    }
    const onFocusIn = (event: FocusEvent) => {
      const node = ref.current;
      const target = event.target as Node | null;
      // Popovers opened from inside the dialog live in body portals; let them have focus.
      // Another open dialog keeps its own focus too: two traps pulling focus back and
      // forth recurse until the stack overflows.
      const elsewhere =
        target instanceof Element && !!target.closest('[data-wd-popover], [role="dialog"]');
      if (node && target && !node.contains(target) && !elsewhere) {
        (focusableWithin(node)[0] ?? node).focus();
      }
    };
    document.addEventListener('focusin', onFocusIn);
    return () => {
      document.removeEventListener('focusin', onFocusIn);
      previous?.focus?.();
    };
  }, [open, initialFocus]);

  if (!open) return null;

  const ok = () => {
    if (onOk?.() !== false) onClose();
  };

  return createPortal(
    <div className="wd-dialog-backdrop">
      <div
        ref={ref}
        role="dialog"
        aria-modal="true"
        aria-labelledby={titleId}
        tabIndex={-1}
        className={cx('wd-dialog', className)}
        style={width ? { width } : undefined}
        onKeyDown={(event) => {
          if (event.key === 'Escape' && !event.defaultPrevented) {
            event.preventDefault();
            event.stopPropagation();
            onClose();
          } else if (event.key === 'Tab') {
            const items = focusableWithin(event.currentTarget);
            const first = items[0];
            const last = items.at(-1);
            if (!first || !last) {
              event.preventDefault();
            } else if (event.shiftKey && document.activeElement === first) {
              event.preventDefault();
              last.focus();
            } else if (!event.shiftKey && document.activeElement === last) {
              event.preventDefault();
              first.focus();
            }
          }
        }}
      >
        <div className="wd-dialog-header">
          <h2 id={titleId} className="wd-dialog-title">
            {title}
          </h2>
          <IconButton label="Close" icon="close" noTooltip tabIndex={-1} onClick={onClose} />
        </div>
        <form
          className="wd-dialog-form"
          onSubmit={(event) => {
            event.preventDefault();
            if (!okDisabled) ok();
          }}
        >
          <div className="wd-dialog-body">{children}</div>
          {footer === undefined ? (
            <div className="wd-dialog-footer">
              <Button type="submit" variant="primary" disabled={okDisabled}>
                {okLabel}
              </Button>
              <Button onClick={onClose}>{cancelLabel}</Button>
            </div>
          ) : (
            footer !== null && <div className="wd-dialog-footer">{footer}</div>
          )}
        </form>
      </div>
    </div>,
    document.body,
  );
}
