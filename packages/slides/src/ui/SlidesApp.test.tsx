// @vitest-environment jsdom
import { act, cleanup, fireEvent, render, screen, within } from '@testing-library/react';
import { afterEach, describe, expect, it, vi } from 'vitest';
import type { EditorHost } from '../host';
import { createAutoShape, createPresentation, textFrom } from '../model/ops';
import { MediaStore } from '../model/store';
import type { AutoShape } from '../model/types';
import { exportPptx, importPptx } from '../pptx/convert';
import { SlidesApp } from './SlidesApp';

afterEach(cleanup);

const thumbs = () => within(screen.getByRole('listbox', { name: 'Slides' })).getAllByRole('option');

function fakeHost() {
  const saved: Uint8Array[] = [];
  const host: EditorHost & { titles: string[]; dirty: boolean[]; saved: Uint8Array[] } = {
    platform: 'windows',
    titles: [],
    dirty: [],
    saved,
    save: vi.fn(async (data: Uint8Array) => {
      saved.push(data);
      return 'Deck.pptx';
    }),
    setTitle(title) {
      this.titles.push(title);
    },
    setDirty(dirty) {
      this.dirty.push(dirty);
    },
    print: vi.fn(),
  };
  return host;
}

const key = (k: string, extra: Partial<KeyboardEventInit> = {}) =>
  act(async () => {
    fireEvent.keyDown(window, { key: k, ...extra });
  });

describe('SlidesApp', () => {
  it('renders the PowerPoint-style chrome for a new presentation', () => {
    const host = fakeHost();
    render(<SlidesApp host={host} />);
    expect(screen.getAllByRole('tab').map((t) => t.textContent)).toEqual([
      'Home',
      'Insert',
      'Design',
      'Transitions',
      'Animations',
      'Slide Show',
      'View',
    ]);
    expect(thumbs()).toHaveLength(1);
    expect(screen.getByText('Slide 1 of 1')).toBeTruthy();
    expect(host.titles.at(-1)).toBe('Presentation1 - Workdeck Slides');
  }, 20_000);

  it('adds slides with Ctrl+M, undoes, and saves pptx through the host', async () => {
    const host = fakeHost();
    render(<SlidesApp host={host} />);
    await key('m', { ctrlKey: true });
    await key('m', { ctrlKey: true });
    expect(thumbs()).toHaveLength(3);
    expect(host.dirty.at(-1)).toBe(true);
    await key('z', { ctrlKey: true });
    expect(thumbs()).toHaveLength(2);
    await key('s', { ctrlKey: true });
    expect(host.save).toHaveBeenCalledWith(expect.any(Uint8Array), 'pptx', { saveAs: false });
    expect(host.dirty.at(-1)).toBe(false);
    expect(host.titles.at(-1)).toBe('Deck.pptx - Workdeck Slides');
    const back = importPptx(host.saved[0]!, new MediaStore());
    expect(back.slides.map((s) => s.layout)).toEqual(['title', 'titleContent']);
    await key('F12');
    expect(host.save).toHaveBeenLastCalledWith(expect.any(Uint8Array), 'pptx', { saveAs: true });
  }, 20_000);

  it('opens a pptx file and runs a slide show with keyboard navigation', async () => {
    const media = new MediaStore();
    const deck = createPresentation();
    (deck.slides[0]!.shapes[0] as AutoShape).text = textFrom('Opening title');
    const second = structuredClone(deck.slides[0]!);
    second.id = 'second';
    second.notes = 'Remember the demo';
    const box = createAutoShape('rect', { x: 10, y: 10, w: 50, h: 50 });
    second.shapes = [box];
    second.animations = [
      {
        id: 'a1',
        shapeId: box.id,
        kind: 'entrance',
        effect: 'fade',
        trigger: 'onClick',
        duration: 300,
      },
    ];
    deck.slides.push(second);
    const host = fakeHost();
    render(<SlidesApp host={host} file={{ name: 'Talk.pptx', data: exportPptx(deck, media) }} />);
    expect(host.titles.at(-1)).toBe('Talk.pptx - Workdeck Slides');
    expect(thumbs()).toHaveLength(2);
    expect(document.body.textContent).toContain('Opening title');

    await key('F5');
    const show = screen.getByRole('dialog', { name: 'Slide show' });
    expect(show.querySelector('[aria-label="Slide 1"]')).toBeTruthy();
    await key('ArrowRight');
    expect(show.querySelector('[aria-label="Slide 2"]')).toBeTruthy();
    // The rectangle waits for its click.
    expect(show.querySelectorAll('[data-shape-id]')).toHaveLength(0);
    await key(' ');
    expect(show.querySelectorAll('[data-shape-id]')).toHaveLength(1);
    await key('P', { shiftKey: true });
    expect(within(show).getByLabelText('Speaker notes').textContent).toBe('Remember the demo');
    expect(within(show).getByText('Slide 2 of 2')).toBeTruthy();
    await key('Escape');
    expect(screen.queryByRole('dialog', { name: 'Slide show' })).toBeNull();
  }, 20_000);

  it('inserts and formats shapes from the ribbon and keyboard', async () => {
    const host = fakeHost();
    render(<SlidesApp host={host} />);
    fireEvent.click(screen.getByRole('tab', { name: 'Insert' }));
    await act(async () => {
      fireEvent.click(screen.getByRole('button', { name: 'Text Box' }));
    });
    // A new text box opens straight into text editing.
    const editor = screen.getByRole('textbox', { name: 'Text' });
    expect(editor.getAttribute('contenteditable')).toBe('true');
    editor.innerHTML = '<p class="wd-sl-p" data-level="0" data-b=""><span>Hello</span></p>';
    await act(async () => {
      fireEvent.input(editor);
    });
    await act(async () => {
      fireEvent.keyDown(editor, { key: 'Escape' });
    });
    expect(screen.queryByRole('textbox', { name: 'Text' })).toBeNull();
    expect(document.querySelector('.wd-sl-stage')?.textContent).toContain('Hello');
    await key('d', { ctrlKey: true });
    await key('a', { ctrlKey: true });
    expect(document.querySelectorAll('.wd-sl-stage [data-anim]').length).toBe(4);
    await key('g', { ctrlKey: true });
    expect(document.querySelectorAll('.wd-sl-stage [data-anim]').length).toBe(1);
    await key('Delete');
    expect(document.querySelectorAll('.wd-sl-stage [data-anim]').length).toBe(0);
  }, 20_000);
});

describe('SlidesApp assistant', () => {
  it('chats about the deck and adds a written reply to the notes', async () => {
    const deck = createPresentation();
    (deck.slides[0]!.shapes[0] as AutoShape).text = textFrom('Opening title');
    const assistant = vi.fn(async () => 'Here you go:\n```text\nA short summary.\n```');
    render(
      <SlidesApp
        host={{ ...fakeHost(), assistant }}
        file={{ name: 'Talk.pptx', data: exportPptx(deck, new MediaStore()) }}
      />,
    );

    fireEvent.click(screen.getByRole('button', { name: 'Ask the assistant' }));
    fireEvent.click(screen.getByRole('button', { name: 'Summarize the presentation' }));
    fireEvent.click(await screen.findByRole('button', { name: 'Add to notes' }));
    expect(assistant).toHaveBeenCalledWith({
      context: 'Slide 1 (current):\nOpening title',
      messages: [{ role: 'user', content: 'Summarize the presentation' }],
    });
    expect((screen.getByLabelText('Speaker notes') as HTMLTextAreaElement).value).toBe(
      'A short summary.',
    );
  }, 20_000);
});
