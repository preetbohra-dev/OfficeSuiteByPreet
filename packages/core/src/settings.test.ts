import { describe, expect, it, vi } from 'vitest';
import { Settings } from './settings';

describe('Settings', () => {
  const defaults = { theme: 'system', autosaveMinutes: 5 };

  it('applies stored values and ignores stale or mistyped ones', () => {
    const stored = { theme: 'dark', autosaveMinutes: 'ten', removed: true } as never;
    const settings = new Settings(defaults, stored);
    expect(settings.toJSON()).toEqual({ theme: 'dark', autosaveMinutes: 5 });
  });

  it('emits only on real changes and can reset', () => {
    const settings = new Settings(defaults);
    const listener = vi.fn();
    settings.changed.on(listener);
    settings.set('theme', 'system');
    expect(listener).not.toHaveBeenCalled();
    settings.set('theme', 'light');
    settings.reset('theme');
    expect(listener).toHaveBeenCalledTimes(2);
    expect(settings.get('theme')).toBe('system');
  });
});
