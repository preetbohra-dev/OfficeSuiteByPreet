// @vitest-environment jsdom
import { act, cleanup, fireEvent, render, screen } from '@testing-library/react';
import { afterEach, describe, expect, it } from 'vitest';
import { CommandRegistry } from '@workdeck/core';
import { useState } from 'react';
import { CommandPalette } from './CommandPalette';
import { CommandProvider } from './commands';

afterEach(cleanup);

function setup() {
  const registry = new CommandRegistry();
  const ran: string[] = [];
  for (const [id, label, shortcut] of [
    ['format.bold', 'Bold', 'Mod+B'],
    ['format.painter', 'Format Painter', undefined],
    ['insert.table', 'Insert Table', undefined],
    ['file.save', 'Save', 'Mod+S'],
  ] as const)
    registry.register({ id, label, shortcut, run: () => void ran.push(id) });
  registry.register({ id: 'disabled', label: 'Bookmark', isEnabled: () => false, run: () => {} });

  function Harness() {
    const [open, setOpen] = useState(true);
    return (
      <CommandProvider registry={registry} ctx={undefined} platform="windows">
        <button onClick={() => setOpen(true)}>open palette</button>
        <CommandPalette open={open} onClose={() => setOpen(false)} />
      </CommandProvider>
    );
  }
  render(<Harness />);
  return { ran };
}

const input = () => screen.getByRole('combobox');
const options = () => screen.getAllByRole('option').map((o) => o.textContent);

describe('CommandPalette', () => {
  it('focuses the search box and lists commands with shortcuts', () => {
    setup();
    expect(document.activeElement).toBe(input());
    expect(screen.getByRole('option', { name: /Bold/ }).textContent).toContain('Ctrl+B');
  });

  it('searches, moves with arrows and runs with Enter', async () => {
    const { ran } = setup();
    fireEvent.change(input(), { target: { value: 'b' } });
    expect(options()[0]).toContain('Bold');
    fireEvent.change(input(), { target: { value: 'fmtp' } });
    expect(options()).toHaveLength(1);
    expect(options()[0]).toContain('Format Painter');
    await act(async () => {
      fireEvent.keyDown(input(), { key: 'Enter' });
    });
    expect(ran).toEqual(['format.painter']);
    expect(screen.queryByRole('dialog')).toBeNull();
  });

  it('arrow keys change the active option', async () => {
    const { ran } = setup();
    fireEvent.change(input(), { target: { value: 'a' } });
    const first = options()[0];
    fireEvent.keyDown(input(), { key: 'ArrowDown' });
    const active = screen
      .getAllByRole('option')
      .find((o) => o.getAttribute('aria-selected') === 'true');
    expect(active?.textContent).not.toBe(first);
    await act(async () => {
      fireEvent.keyDown(input(), { key: 'Enter' });
    });
    expect(ran).toHaveLength(1);
  });

  it('shows recent commands first after running one', async () => {
    setup();
    fireEvent.change(input(), { target: { value: 'save' } });
    await act(async () => {
      fireEvent.keyDown(input(), { key: 'Enter' });
    });
    fireEvent.click(screen.getByText('open palette'));
    expect(options()[0]).toContain('Save');
    expect(options()[0]).toContain('Recent');
  });

  it('does not run disabled commands and closes on Escape', () => {
    const { ran } = setup();
    fireEvent.change(input(), { target: { value: 'bookmark' } });
    fireEvent.keyDown(input(), { key: 'Enter' });
    expect(ran).toEqual([]);
    expect(screen.getByRole('dialog')).toBeTruthy();
    fireEvent.keyDown(input(), { key: 'Escape' });
    expect(screen.queryByRole('dialog')).toBeNull();
  });
});
