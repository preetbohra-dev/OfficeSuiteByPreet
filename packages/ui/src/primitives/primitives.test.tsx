// @vitest-environment jsdom
import { act, cleanup, fireEvent, render, screen } from '@testing-library/react';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { CommandRegistry } from '@workdeck/core';
import { useState } from 'react';
import { CommandProvider } from '../commands';
import { Dialog } from './Dialog';
import { Menu, type MenuItemDef } from './Menu';
import { NumberField } from './fields';

afterEach(cleanup);

describe('Dialog', () => {
  function Harness({ onOk }: { onOk?: () => void }) {
    const [open, setOpen] = useState(false);
    return (
      <>
        <button onClick={() => setOpen(true)}>launch</button>
        <Dialog open={open} title="Font" onClose={() => setOpen(false)} onOk={onOk}>
          <input aria-label="first" />
          <input aria-label="second" />
        </Dialog>
      </>
    );
  }

  it('two open dialogs do not fight over focus', () => {
    // Each trap used to pull focus back into its own dialog, recursing until the stack overflowed.
    render(
      <>
        <Dialog open title="One" onClose={() => {}}>
          <input aria-label="in one" />
        </Dialog>
        <Dialog open title="Two" onClose={() => {}}>
          <input aria-label="in two" />
        </Dialog>
      </>,
    );
    const two = screen.getByLabelText('in two');
    expect(() => two.focus()).not.toThrow();
    expect(document.activeElement).toBe(two);
    const one = screen.getByLabelText('in one');
    expect(() => one.focus()).not.toThrow();
    expect(document.activeElement).toBe(one);
  });

  it('traps focus, closes on Escape and restores focus', () => {
    render(<Harness />);
    const launch = screen.getByText('launch');
    launch.focus();
    fireEvent.click(launch);
    const dialog = screen.getByRole('dialog', { name: 'Font' });
    const first = screen.getByLabelText('first');
    expect(document.activeElement).toBe(first);

    const cancel = screen.getByRole('button', { name: 'Cancel' });
    cancel.focus();
    fireEvent.keyDown(cancel, { key: 'Tab' });
    expect(document.activeElement).toBe(first);
    fireEvent.keyDown(first, { key: 'Tab', shiftKey: true });
    expect(document.activeElement).toBe(cancel);

    // Focus escaping the dialog is pulled back in.
    act(() => launch.focus());
    expect(dialog.contains(document.activeElement)).toBe(true);

    fireEvent.keyDown(dialog, { key: 'Escape' });
    expect(screen.queryByRole('dialog')).toBeNull();
    expect(document.activeElement).toBe(launch);
  });

  it('submits OK on Enter', () => {
    const onOk = vi.fn();
    render(<Harness onOk={onOk} />);
    fireEvent.click(screen.getByText('launch'));
    fireEvent.submit(screen.getByLabelText('first'));
    expect(onOk).toHaveBeenCalledOnce();
    expect(screen.queryByRole('dialog')).toBeNull();
  });
});

describe('Menu', () => {
  it('shows command state, navigates with arrows and opens submenus', async () => {
    const registry = new CommandRegistry();
    const ran: string[] = [];
    registry.register({
      id: 'ruler',
      label: 'Ruler',
      isChecked: () => true,
      run: () => void ran.push('ruler'),
    });
    registry.register({
      id: 'grid',
      label: 'Gridlines',
      shortcut: 'Mod+G',
      run: () => void ran.push('grid'),
    });
    const items: MenuItemDef[] = [
      { id: 'ruler', command: 'ruler' },
      { type: 'separator' },
      { id: 'grid', command: 'grid' },
      {
        id: 'more',
        label: 'More',
        items: [{ id: 'sub', label: 'Sub item', onSelect: () => ran.push('sub') }],
      },
    ];
    const onClose = vi.fn();
    const anchor = document.createElement('button');
    document.body.append(anchor);
    render(
      <CommandProvider registry={registry} ctx={undefined} platform="windows">
        <Menu items={items} anchor={anchor} open onClose={onClose} aria-label="View" />
      </CommandProvider>,
    );
    const ruler = screen.getByRole('menuitemcheckbox', { name: /Ruler/ });
    expect(ruler.getAttribute('aria-checked')).toBe('true');
    expect(screen.getByRole('menuitem', { name: /Gridlines/ }).textContent).toContain('Ctrl+G');
    expect(document.activeElement).toBe(ruler);

    fireEvent.keyDown(ruler, { key: 'ArrowDown' });
    const grid = screen.getByRole('menuitem', { name: /Gridlines/ });
    expect(document.activeElement).toBe(grid);
    fireEvent.keyDown(grid, { key: 'ArrowDown' });
    const more = screen.getByRole('menuitem', { name: /More/ });
    expect(document.activeElement).toBe(more);
    fireEvent.keyDown(more, { key: 'ArrowRight' });
    expect(more.getAttribute('aria-expanded')).toBe('true');
    await act(async () => {
      fireEvent.click(screen.getByRole('menuitem', { name: 'Sub item' }));
    });
    expect(ran).toEqual(['sub']);
    expect(onClose).toHaveBeenCalledWith('select');
    anchor.remove();
  });
});

describe('NumberField', () => {
  it('steps with arrow keys, clamps and parses typed units', () => {
    function Harness() {
      const [v, setV] = useState(11);
      return <NumberField aria-label="Size" value={v} onChange={setV} min={1} max={12} unit="pt" />;
    }
    render(<Harness />);
    const input = screen.getByRole('spinbutton') as HTMLInputElement;
    expect(input.value).toBe('11 pt');
    fireEvent.keyDown(input, { key: 'ArrowUp' });
    fireEvent.keyDown(input, { key: 'ArrowUp' });
    expect(input.value).toBe('12 pt');
    fireEvent.focus(input);
    fireEvent.change(input, { target: { value: '5pt' } });
    fireEvent.blur(input);
    expect(input.value).toBe('5 pt');
  });
});
