// @vitest-environment jsdom
import { act, cleanup, fireEvent, render, screen } from '@testing-library/react';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { CommandRegistry } from '@workdeck/core';
import { useState } from 'react';
import { CommandProvider } from '../commands';
import { Ribbon } from './Ribbon';
import type { RibbonDefinition } from './types';

afterEach(cleanup);

interface Ctx {
  bold: boolean;
  canPaste: boolean;
}

function setup(options: { width?: number; table?: boolean; ctx?: Partial<Ctx> } = {}) {
  const registry = new CommandRegistry<Ctx>();
  const ran: string[] = [];
  const onFile = vi.fn();
  registry.register({
    id: 'bold',
    label: 'Bold',
    shortcut: 'Mod+B',
    isChecked: (c) => c.bold,
    run: () => void ran.push('bold'),
  });
  registry.register({
    id: 'paste',
    label: 'Paste',
    isEnabled: (c) => c.canPaste,
    run: () => void ran.push('paste'),
  });
  registry.register({ id: 'italic', label: 'Italic', run: () => void ran.push('italic') });
  registry.register({ id: 'table', label: 'Table', run: () => void ran.push('table') });
  registry.register({ id: 'font.dialog', label: 'Font…', run: () => void ran.push('dialog') });

  const definition = (table: boolean): RibbonDefinition => ({
    fileTab: { onOpen: onFile },
    tabs: [
      {
        id: 'home',
        label: 'Home',
        keytip: 'H',
        groups: [
          {
            id: 'clipboard',
            label: 'Clipboard',
            controls: [
              { type: 'button', id: 'paste', command: 'paste', size: 'large', keytip: 'V' },
            ],
          },
          {
            id: 'font',
            label: 'Font',
            dialogLauncher: 'font.dialog',
            controls: [
              { type: 'toggle', id: 'bold', command: 'bold', keytip: '1' },
              { type: 'toggle', id: 'italic', command: 'italic', keytip: '2' },
            ],
          },
        ],
      },
      {
        id: 'insert',
        label: 'Insert',
        keytip: 'N',
        groups: [
          {
            id: 'tables',
            label: 'Tables',
            controls: [{ type: 'button', id: 'tbl', command: 'table', size: 'large', keytip: 'T' }],
          },
        ],
      },
      {
        id: 'table-design',
        label: 'Table Design',
        keytip: 'JT',
        visible: table,
        contextual: { id: 'table', label: 'Table', color: 'green' },
        groups: [],
      },
    ],
  });

  let setCtx: (ctx: Ctx) => void = () => {};
  let setTable: (v: boolean) => void = () => {};
  function Harness() {
    const [ctx, set] = useState<Ctx>({ bold: false, canPaste: true, ...options.ctx });
    const [table, setT] = useState(!!options.table);
    setCtx = set;
    setTable = setT;
    return (
      <CommandProvider registry={registry} ctx={ctx} platform="windows">
        <Ribbon definition={definition(table)} width={options.width ?? 2000} />
      </CommandProvider>
    );
  }
  const utils = render(<Harness />);
  return {
    ...utils,
    ran,
    onFile,
    setCtx: (ctx: Ctx) => act(() => setCtx(ctx)),
    setTable: (v: boolean) => act(() => setTable(v)),
    keytips: () => [...utils.container.querySelectorAll('.wd-keytip')].map((el) => el.textContent),
  };
}

function pressAlt() {
  fireEvent.keyDown(window, { key: 'Alt', altKey: true });
  fireEvent.keyUp(window, { key: 'Alt' });
}

function press(key: string) {
  fireEvent.keyDown(window, { key });
}

describe('Ribbon command state', () => {
  it('reflects enabled and checked state from the registry', () => {
    const r = setup({ ctx: { canPaste: false } });
    const paste = screen.getByRole('button', { name: 'Paste' }) as HTMLButtonElement;
    const bold = screen.getByRole('button', { name: 'Bold' });
    expect(paste.disabled).toBe(true);
    expect(bold.getAttribute('aria-pressed')).toBe('false');
    expect(bold.getAttribute('aria-keyshortcuts')).toBe('Ctrl+B');

    r.setCtx({ bold: true, canPaste: true });
    expect(paste.disabled).toBe(false);
    expect(bold.getAttribute('aria-pressed')).toBe('true');
  });

  it('runs the command on click', async () => {
    const r = setup();
    await act(async () => {
      fireEvent.click(screen.getByRole('button', { name: 'Bold' }));
    });
    expect(r.ran).toEqual(['bold']);
  });

  it('uses tablist/tab/toolbar roles and switches tabs with arrow keys', () => {
    setup();
    const tabs = screen.getAllByRole('tab');
    expect(tabs.map((t) => t.textContent)).toEqual(['Home', 'Insert']);
    expect(screen.getByRole('toolbar', { name: 'Home' })).toBeTruthy();
    tabs[0]!.focus();
    fireEvent.keyDown(tabs[0]!, { key: 'ArrowRight' });
    expect(screen.getByRole('tab', { name: 'Insert' }).getAttribute('aria-selected')).toBe('true');
    expect(screen.getByRole('button', { name: 'Table' })).toBeTruthy();
  });

  it('shows contextual tabs only while visible', () => {
    const r = setup();
    expect(screen.queryByRole('tab', { name: 'Table Design' })).toBeNull();
    r.setTable(true);
    expect(screen.getByRole('tab', { name: 'Table Design' })).toBeTruthy();
    r.setTable(false);
    expect(screen.queryByRole('tab', { name: 'Table Design' })).toBeNull();
  });

  it('collapses groups into dropdown buttons when narrow', () => {
    setup({ width: 120 });
    const font = screen.getByRole('button', { name: /Font/ });
    expect(font.getAttribute('aria-haspopup')).toBe('dialog');
    expect(screen.queryByRole('button', { name: 'Bold' })).toBeNull();
    fireEvent.click(font);
    expect(screen.getByRole('button', { name: 'Bold' })).toBeTruthy();
  });

  it('collapses and restores the panel with Ctrl+F1', () => {
    setup();
    expect(screen.queryByRole('tabpanel')).toBeTruthy();
    fireEvent.keyDown(window, { key: 'F1', ctrlKey: true });
    expect(screen.queryByRole('tabpanel')).toBeNull();
    // A tab click shows it floating; Ctrl+F1 pins it again.
    fireEvent.click(screen.getByRole('tab', { name: 'Home' }));
    expect(screen.queryByRole('tabpanel')).toBeTruthy();
    fireEvent.keyDown(window, { key: 'F1', ctrlKey: true });
    expect(screen.getByRole('button', { name: 'Collapse the ribbon' })).toBeTruthy();
  });
});

describe('KeyTips', () => {
  it('Alt shows tab tips, a letter shows control tips, a letter runs the command', async () => {
    const r = setup();
    expect(r.keytips()).toEqual([]);
    pressAlt();
    expect(r.keytips()).toEqual(['F', 'H', 'N']);
    press('h');
    expect(r.keytips()).toEqual(expect.arrayContaining(['V', '1', '2']));
    await act(async () => press('1'));
    expect(r.ran).toEqual(['bold']);
    expect(r.keytips()).toEqual([]);
  });

  it('Escape steps back one level, then exits', () => {
    const r = setup();
    pressAlt();
    press('N');
    expect(r.keytips()).toContain('T');
    expect(screen.getByRole('tab', { name: 'Insert' }).getAttribute('aria-selected')).toBe('true');
    press('Escape');
    expect(r.keytips()).toEqual(['F', 'H', 'N']);
    press('Escape');
    expect(r.keytips()).toEqual([]);
  });

  it('handles two-letter tips and the File tab', () => {
    const r = setup({ table: true });
    pressAlt();
    expect(r.keytips()).toContain('JT');
    press('J');
    expect(r.keytips()).toEqual(['JT']);
    press('T');
    expect(screen.getByRole('tab', { name: 'Table Design' }).getAttribute('aria-selected')).toBe(
      'true',
    );
    press('Escape');
    press('F');
    expect(r.onFile).toHaveBeenCalledOnce();
  });

  it('pressing Alt again hides the tips', () => {
    const r = setup();
    pressAlt();
    expect(r.keytips().length).toBeGreaterThan(0);
    pressAlt();
    expect(r.keytips()).toEqual([]);
  });
});
