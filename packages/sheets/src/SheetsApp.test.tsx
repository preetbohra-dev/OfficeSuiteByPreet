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
});
