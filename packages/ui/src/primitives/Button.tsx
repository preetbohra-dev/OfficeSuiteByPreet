import type { ButtonHTMLAttributes, ReactNode, Ref } from 'react';
import { renderIcon, type IconSource } from '../icons';
import { cx } from '../util';
import { Tooltip } from './Tooltip';

export type ButtonVariant = 'default' | 'primary' | 'subtle';

export interface ButtonProps extends ButtonHTMLAttributes<HTMLButtonElement> {
  variant?: ButtonVariant;
  icon?: IconSource;
  ref?: Ref<HTMLButtonElement>;
  children?: ReactNode;
}

export function Button({
  variant = 'default',
  icon,
  className,
  type = 'button',
  children,
  ...rest
}: ButtonProps) {
  return (
    <button type={type} className={cx('wd-button', `wd-button--${variant}`, className)} {...rest}>
      {renderIcon(icon, 16)}
      {children !== undefined && children !== null && <span>{children}</span>}
    </button>
  );
}

export interface IconButtonProps extends Omit<ButtonHTMLAttributes<HTMLButtonElement>, 'children'> {
  /** Accessible name and tooltip title. */
  label: string;
  icon: IconSource;
  shortcut?: string;
  description?: string;
  /** Renders aria-pressed for toggle buttons. */
  pressed?: boolean;
  size?: number;
  ref?: Ref<HTMLButtonElement>;
  /** Skip the tooltip wrapper, e.g. when the parent already provides one. */
  noTooltip?: boolean;
}

export function IconButton({
  label,
  icon,
  shortcut,
  description,
  pressed,
  size = 16,
  className,
  type = 'button',
  noTooltip,
  ...rest
}: IconButtonProps) {
  const button = (
    <button
      type={type}
      aria-label={label}
      aria-pressed={pressed}
      aria-keyshortcuts={shortcut}
      className={cx('wd-button', 'wd-button--subtle', 'wd-icon-button', className)}
      {...rest}
    >
      {renderIcon(icon, size)}
    </button>
  );
  if (noTooltip) return button;
  return (
    <Tooltip title={label} shortcut={shortcut} description={description}>
      {button}
    </Tooltip>
  );
}
