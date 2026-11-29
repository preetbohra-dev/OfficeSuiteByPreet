// @vitest-environment jsdom
import { cleanup, fireEvent, render, screen } from '@testing-library/react';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { fillPageFields } from '../schema';
import { HeaderFooterDialog } from './HeaderFooterDialog';

afterEach(cleanup);

describe('HeaderFooterDialog', () => {
  it('offers a page number footer and applies it', () => {
    const onApply = vi.fn();
    render(
      <HeaderFooterDialog
        open="pageNumber"
        header={null}
        footer={null}
        onApply={onApply}
        onClose={() => {}}
      />,
    );
    expect((screen.getByLabelText('Footer text') as HTMLTextAreaElement).value).toBe(
      'Page {PAGE} of {NUMPAGES}',
    );
    fireEvent.click(screen.getByRole('button', { name: 'OK' }));
    expect(onApply).toHaveBeenCalledWith(null, {
      text: 'Page {PAGE} of {NUMPAGES}',
      align: 'center',
    });
  });

  it('hands back an unchanged header as-is, so pictures in it survive', () => {
    const onApply = vi.fn();
    const header = { text: 'ACME', complex: true };
    render(
      <HeaderFooterDialog
        open="header"
        header={header}
        footer={null}
        onApply={onApply}
        onClose={() => {}}
      />,
    );
    expect(screen.queryByRole('note')).toBeNull();
    fireEvent.click(screen.getByRole('button', { name: 'OK' }));
    expect(onApply.mock.calls[0]![0]).toBe(header);
  });

  it('warns before replacing a complex header, and an empty box removes it', () => {
    const onApply = vi.fn();
    render(
      <HeaderFooterDialog
        open="header"
        header={{ text: 'ACME', complex: true }}
        footer={null}
        onApply={onApply}
        onClose={() => {}}
      />,
    );
    fireEvent.change(screen.getByLabelText('Header text'), { target: { value: '' } });
    expect(screen.getByRole('note').textContent).toMatch(/replaces them/);
    fireEvent.click(screen.getByRole('button', { name: 'OK' }));
    expect(onApply).toHaveBeenCalledWith(null, null);
  });
});

describe('fillPageFields', () => {
  it('fills page numbers and leaves other braces alone', () => {
    expect(fillPageFields('Page {PAGE} of {NUMPAGES} {other}', 3, 9)).toBe('Page 3 of 9 {other}');
  });
});
