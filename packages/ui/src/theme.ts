export type ThemeName = 'light' | 'dark' | 'high-contrast';
export type ThemeSetting = ThemeName | 'system';

/**
 * Applies a theme by setting `data-theme` on `root` (default: <html>). `system` removes
 * the attribute so styles.css follows `prefers-color-scheme` and `forced-colors`.
 */
export function applyTheme(setting: ThemeSetting, root?: HTMLElement): void {
  const el = root ?? document.documentElement;
  if (setting === 'system') el.removeAttribute('data-theme');
  else el.setAttribute('data-theme', setting);
}

/** The theme `system` currently resolves to. */
export function resolveSystemTheme(): ThemeName {
  if (typeof window === 'undefined' || !window.matchMedia) return 'light';
  if (window.matchMedia('(forced-colors: active)').matches) return 'high-contrast';
  return window.matchMedia('(prefers-color-scheme: dark)').matches ? 'dark' : 'light';
}
