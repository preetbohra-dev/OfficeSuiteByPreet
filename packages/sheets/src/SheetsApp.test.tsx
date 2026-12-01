// @vitest-environment jsdom
import { cleanup, fireEvent, render, screen } from '@testing-library/react';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { SheetsApp } from './SheetsApp';

function host() {
  return {
    platform: 'windows' as const,
    save: vi.fn(async (_d: Uint8Array, format: string) => `Book1.${format}`),
    setTitle: vi.fn(),
    setDirty: vi.fn(),
    print: vi.fn(),
  };
}

afterEach(cleanup);

function formulaBar(): string {
  return (screen.getByLabelText('Formula Bar') as HTMLTextAreaElement).value;
}

describe('SheetsApp keyboard', () => {
  it('Delete clears the selected cells', () => {
    render(<SheetsApp host={host()} />);
    const editor = screen.getByLabelText('Cell editor');
    editor.focus();

    // Type 5 into A1 and 6 into A2, then go back up and select both.
    for (const text of ['5', '6']) {
      fireEvent.input(editor, { target: { value: text } });
      fireEvent.keyDown(editor, { key: 'Enter' });
    }
    fireEvent.keyDown(editor, { key: 'ArrowUp' });
    fireEvent.keyDown(editor, { key: 'ArrowUp' });
    expect(formulaBar()).toBe('5');
    fireEvent.keyDown(editor, { key: 'ArrowDown', shiftKey: true });

    fireEvent.keyDown(editor, { key: 'Delete' });
    expect(formulaBar()).toBe('');
    fireEvent.keyDown(editor, { key: 'ArrowDown' });
    expect(formulaBar()).toBe('');
  });

  it('Fill Down on the whole sheet stops at the used area instead of freezing', () => {
    render(<SheetsApp host={host()} />);
    const editor = screen.getByLabelText('Cell editor');
    editor.focus();
    for (const text of ['7', '']) {
      if (text) fireEvent.input(editor, { target: { value: text } });
      fireEvent.keyDown(editor, { key: 'Enter' });
    }
    fireEvent.input(editor, { target: { value: 'x' } });
    fireEvent.keyDown(editor, { key: 'Enter' }); // A3 = x, so the used area is A1:A3
    const started = performance.now();
    fireEvent.keyDown(editor, { key: ' ', ctrlKey: true }); // select all of column A
    fireEvent.keyDown(editor, { key: 'd', ctrlKey: true });
    expect(performance.now() - started).toBeLessThan(2000);
    // The cursor was on A4; A3 ("x") is inside the used area, so Fill Down replaced it.
    fireEvent.keyDown(editor, { key: 'ArrowUp' });
    expect(formulaBar()).toBe('7');
  });

  it('Backspace clears a multi-cell selection, and Delete works with focus on the ribbon', () => {
    render(<SheetsApp host={host()} />);
    const editor = screen.getByLabelText('Cell editor');
    editor.focus();
    for (const text of ['1', '2']) {
      fireEvent.input(editor, { target: { value: text } });
      fireEvent.keyDown(editor, { key: 'Enter' });
    }
    fireEvent.keyDown(editor, { key: 'ArrowUp' });
    fireEvent.keyDown(editor, { key: 'ArrowUp', shiftKey: true });
    fireEvent.keyDown(editor, { key: 'Backspace' });
    expect(formulaBar()).toBe('');

    // Collapse the selection (Enter inside a range moves within it, like Excel).
    fireEvent.keyDown(editor, { key: 'ArrowDown' });
    fireEvent.input(editor, { target: { value: '3' } });
    fireEvent.keyDown(editor, { key: 'Enter' });
    fireEvent.keyDown(editor, { key: 'ArrowUp' });
    expect(formulaBar()).toBe('3');
    const ribbonTab = screen.getByRole('tab', { name: /^Home$/ });
    ribbonTab.focus();
    fireEvent.keyDown(ribbonTab, { key: 'Delete' });
    expect(formulaBar()).toBe('');
  });
});

describe('SheetsApp Wrap Text', () => {
  it('grows the row to fit the wrapped text, and one undo puts it back', () => {
    render(<SheetsApp host={host()} />);
    const editor = screen.getByLabelText('Cell editor');
    editor.focus();
    fireEvent.input(editor, { target: { value: 'A sentence too long to fit on one line' } });
    fireEvent.keyDown(editor, { key: 'Enter' });
    // The idle editor sits on the active cell, so A2's top is row 1's height.
    const row2Top = () => parseFloat(editor.parentElement!.style.top);
    const before = row2Top();

    fireEvent.keyDown(editor, { key: 'ArrowUp' });
    fireEvent.click(screen.getByRole('button', { name: 'Wrap Text' }));
    fireEvent.keyDown(editor, { key: 'ArrowDown' });
    expect(row2Top()).toBeGreaterThan(before);

    fireEvent.keyDown(editor, { key: 'z', ctrlKey: true });
    expect(row2Top()).toBe(before);
  });
});

describe('SheetsApp assistant', () => {
  it('explains the active formula and puts a written formula in the active cell', async () => {
    const assistant = vi.fn(async (r: { action: string }) =>
      r.action === 'explainFormula' ? 'Adds one and two.' : '```=SUM(1,2)```',
    );
    render(<SheetsApp host={{ ...host(), assistant }} />);
    const editor = screen.getByLabelText('Cell editor');
    editor.focus();
    fireEvent.input(editor, { target: { value: '=1+2' } });
    fireEvent.keyDown(editor, { key: 'Enter' });
    fireEvent.keyDown(editor, { key: 'ArrowUp' });

    fireEvent.click(screen.getByRole('button', { name: 'Ask the assistant' }));
    fireEvent.click(screen.getByRole('button', { name: 'Explain formula' }));
    expect(await screen.findByText('Adds one and two.')).toBeTruthy();
    expect(assistant).toHaveBeenLastCalledWith({
      action: 'explainFormula',
      text: '=1+2',
      instruction: undefined,
    });

    fireEvent.change(screen.getByRole('textbox', { name: 'Ask the assistant' }), {
      target: { value: 'add one and two' },
    });
    fireEvent.click(screen.getByRole('button', { name: 'Write formula' }));
    fireEvent.click(await screen.findByRole('button', { name: 'Put in A1' }));
    expect(formulaBar()).toBe('=SUM(1,2)');
  });
});
