import { describe, expect, it, vi } from 'vitest';
import { CommandRegistry } from './commands';

describe('CommandRegistry', () => {
  it('runs enabled commands and skips disabled ones', async () => {
    const registry = new CommandRegistry<{ canEdit: boolean }>();
    const run = vi.fn();
    registry.register({ id: 'bold', label: 'Bold', run, isEnabled: (ctx) => ctx.canEdit });

    expect(await registry.execute('bold', { canEdit: false })).toBe(false);
    expect(run).not.toHaveBeenCalled();
    expect(await registry.execute('bold', { canEdit: true })).toBe(true);
    expect(run).toHaveBeenCalledOnce();
    expect(await registry.execute('missing', { canEdit: true })).toBe(false);
  });

  it('rejects duplicate ids and unregisters', () => {
    const registry = new CommandRegistry();
    const off = registry.register({ id: 'a', label: 'A', run() {} });
    expect(() => registry.register({ id: 'a', label: 'A', run() {} })).toThrow();
    off();
    expect(registry.get('a')).toBeUndefined();
  });

  it('finds commands by key event', () => {
    const registry = new CommandRegistry();
    registry.register({ id: 'save', label: 'Save', shortcut: 'Mod+S', run() {} });
    const event = { key: 's', ctrlKey: true, metaKey: false, altKey: false, shiftKey: false };
    expect(registry.findByEvent(event, 'windows')?.id).toBe('save');
    expect(registry.findByEvent(event, 'mac')).toBeUndefined();
  });

  it('ranks search results', () => {
    const registry = new CommandRegistry();
    registry.register({ id: 'ins-table', label: 'Insert Table', run() {} });
    registry.register({ id: 'table-props', label: 'Table Properties', run() {} });
    registry.register({ id: 'grid', label: 'Gridlines', keywords: ['table lines'], run() {} });
    expect(registry.search('table').map((c) => c.id)).toEqual(['table-props', 'ins-table', 'grid']);
  });
});
