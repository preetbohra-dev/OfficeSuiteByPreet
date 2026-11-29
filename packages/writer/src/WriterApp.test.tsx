// @vitest-environment jsdom
import { readDocx, paragraphText, type DocxParagraph } from '@workdeck/formats-ooxml';
import { act, cleanup, fireEvent, render, screen } from '@testing-library/react';
import { afterEach, describe, expect, it, vi } from 'vitest';
import type { EditorHost } from './host';
import { docToDocx } from './io/docx';
import { doc, docWith, m, p, pa } from './test-utils';
import { WriterApp } from './WriterApp';

afterEach(cleanup);

function fakeHost(saveAs = 'Saved.docx') {
  const saves: { data: Uint8Array; format: string; saveAs: boolean }[] = [];
  const host: EditorHost = {
    platform: 'windows',
    save: vi.fn(async (data: Uint8Array, format: string, opts: { saveAs: boolean }) => {
      saves.push({ data, format, saveAs: opts.saveAs });
      return saveAs;
    }),
    setTitle: vi.fn(),
    setDirty: vi.fn(),
    print: vi.fn(),
  };
  return { host, saves };
}

const editor = () => document.querySelector('.ProseMirror') as HTMLElement;

describe('WriterApp', () => {
  it('opens a docx, edits through the ribbon and saves it back', async () => {
    const { host, saves } = fakeHost('Report.docx');
    const data = docToDocx(doc(pa({ style: 'Heading1' }, 'Report'), p('Body text here')), {
      title: 'Quarterly',
    });
    render(<WriterApp file={{ name: 'Report.docx', data }} host={host} />);
    expect(host.setTitle).toHaveBeenCalledWith('Report.docx - Workdeck Writer');
    expect(editor().textContent).toContain('Body text here');
    expect(screen.getAllByRole('tab').map((t) => t.textContent)).toEqual([
      'Home',
      'Insert',
      'Layout',
      'References',
      'Review',
      'Mailings',
      'View',
    ]);
    expect(screen.getByText('4 words')).toBeTruthy();
    expect(screen.getByText(/Page 1 of 1/)).toBeTruthy();

    // Ctrl+A then Ctrl+B through the command registry.
    await act(async () => {
      fireEvent.click(screen.getByRole('button', { name: 'Select All' }));
    });
    await act(async () => {
      fireEvent.keyDown(editor(), { key: 'b', ctrlKey: true });
    });
    expect(screen.getByRole('button', { name: 'Bold' }).getAttribute('aria-pressed')).toBe('true');
    expect(host.setDirty).toHaveBeenLastCalledWith(true);
    expect(editor().querySelectorAll('strong').length).toBeGreaterThan(0);

    await act(async () => {
      fireEvent.keyDown(editor(), { key: 's', ctrlKey: true });
    });
    expect(saves).toHaveLength(1);
    expect(saves[0]!.format).toBe('docx');
    expect(saves[0]!.saveAs).toBe(false);
    expect(host.setDirty).toHaveBeenLastCalledWith(false);
    const saved = readDocx(saves[0]!.data);
    expect(saved.coreProperties.title).toBe('Quarterly');
    const body = saved.blocks[1] as DocxParagraph;
    expect(paragraphText(body)).toBe('Body text here');
    expect(body.runs[0]!.properties.bold).toBe(true);

    // F12: Save As.
    await act(async () => {
      fireEvent.keyDown(editor(), { key: 'F12' });
    });
    expect(saves[1]!.saveAs).toBe(true);
  }, 20_000);

  it('starts a new document, saves as Markdown and prints', async () => {
    const { host, saves } = fakeHost('Notes.md');
    render(<WriterApp file={{ name: 'Document1.docx', data: new Uint8Array() }} host={host} />);
    expect(screen.getByText('0 words')).toBeTruthy();

    fireEvent.click(screen.getByRole('button', { name: 'File' }));
    fireEvent.click(screen.getByRole('button', { name: 'Save As' }));
    await act(async () => {
      fireEvent.click(screen.getByRole('button', { name: 'Markdown (*.md)' }));
    });
    expect(saves[0]).toMatchObject({ format: 'md', saveAs: true });
    expect(host.setTitle).toHaveBeenLastCalledWith('Notes.md - Workdeck Writer');

    await act(async () => {
      fireEvent.keyDown(editor(), { key: 'p', ctrlKey: true });
    });
    expect(host.print).toHaveBeenCalled();
  }, 20_000);

  it('lists Word shortcuts in the command palette and opens find', async () => {
    const { host } = fakeHost();
    render(<WriterApp host={host} />);
    await act(async () => {
      fireEvent.keyDown(editor(), { key: 'f', ctrlKey: true });
    });
    expect(screen.getByRole('search', { name: 'Find' })).toBeTruthy();
    fireEvent.click(screen.getByRole('button', { name: 'Tell me what you want to do' }));
    const palette = screen.getByRole('dialog', { name: 'Command palette' });
    expect(palette.textContent).toContain('Ctrl+S');
  }, 20_000);

  it('shows, adds, edits, deletes and saves comments', async () => {
    const { host, saves } = fakeHost('Notes.docx');
    host.userName = 'Grace';
    const data = docToDocx(
      docWith(
        { comments: [{ id: 0, author: 'Ada', text: 'Old note' }] },
        p(m(['comment', { id: 0 }], 'First'), ' paragraph'),
        p('Second paragraph'),
      ),
    );
    render(<WriterApp file={{ name: 'Notes.docx', data }} host={host} />);
    const pane = () => screen.queryByRole('complementary', { name: 'Comments' });
    expect(screen.getByRole('textbox', { name: 'Comment by Ada' })).toHaveProperty(
      'value',
      'Old note',
    );

    await act(async () => {
      fireEvent.click(screen.getByRole('button', { name: 'Select All' }));
    });
    await act(async () => {
      fireEvent.keyDown(editor(), { key: 'm', ctrlKey: true, altKey: true });
    });
    const box = screen.getByRole('textbox', { name: 'Comment by Grace' });
    expect(document.activeElement).toBe(box);
    await act(async () => {
      fireEvent.change(box, { target: { value: 'New note' } });
    });
    expect(editor().querySelectorAll('.wd-comment').length).toBeGreaterThan(0);

    // The first comment's delete button.
    await act(async () => {
      fireEvent.click(screen.getAllByRole('button', { name: 'Delete comment' })[0]!);
    });
    expect(screen.queryByRole('textbox', { name: 'Comment by Ada' })).toBeNull();

    await act(async () => {
      fireEvent.keyDown(editor(), { key: 's', ctrlKey: true });
    });
    const saved = readDocx(saves.at(-1)!.data);
    expect(saved.comments).toMatchObject([{ author: 'Grace', text: 'New note' }]);

    await act(async () => {
      fireEvent.click(screen.getByRole('button', { name: 'Close comments' }));
    });
    expect(pane()).toBeNull();
  }, 20_000);
});
