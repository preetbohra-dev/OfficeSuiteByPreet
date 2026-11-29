// @vitest-environment jsdom
import { formatShortcut, parseShortcut } from '@workdeck/core';
import { DOMParser } from 'prosemirror-model';
import { EditorState, TextSelection, type Transaction } from 'prosemirror-state';
import { describe, expect, it } from 'vitest';
import { createEditorState } from './editor';
import { buildRegistry, type EditorLike, type WriterCtx } from './registry';
import { schema } from './schema';
import { doc, m, p, pa } from './test-utils';

function ctxFor(state: EditorState): WriterCtx & { editor: EditorLike } {
  const editor: EditorLike = {
    state,
    dispatch(tr: Transaction) {
      editor.state = editor.state.apply(tr);
    },
    focus() {},
  };
  const noop = () => {};
  return {
    editor,
    save: noop,
    print: noop,
    openBackstage: noop,
    openPalette: noop,
    openFind: noop,
    openWordCount: noop,
    openHeaderFooter: noop,
    pageOf: () => 1,
    openLink: noop,
    pickPicture: noop,
    openTableDialog: noop,
    spellcheck: true,
    setSpellcheck: noop,
    zoom: 100,
    setZoom: noop,
    userName: 'Ada',
    showComments: true,
    setShowComments: noop,
    editFootnote: noop,
    hasAssistant: false,
    showAssistant: false,
    setShowAssistant: noop,
    mergeData: null,
    pickRecipients: noop,
    previewRecord: null,
    setPreviewRecord: noop,
    finishMerge: noop,
    canExport: false,
  };
}

describe('command registry', () => {
  it('binds Word shortcuts without conflicts', () => {
    const registry = buildRegistry();
    const shortcuts = registry
      .list()
      .filter((c) => c.shortcut)
      .map((c) => formatShortcut(parseShortcut(c.shortcut!), 'windows'));
    expect(new Set(shortcuts).size).toBe(shortcuts.length);
    for (const expected of [
      'Ctrl+B',
      'Ctrl+I',
      'Ctrl+U',
      'Ctrl+E',
      'Ctrl+L',
      'Ctrl+R',
      'Ctrl+J',
      'Ctrl+Shift+>',
      'Ctrl+Shift+<',
      'Ctrl+Z',
      'Ctrl+Y',
      'Ctrl+F',
      'Ctrl+H',
      'Ctrl+S',
      'F12',
      'Ctrl+Enter',
      'Ctrl+Alt+1',
      'Ctrl+Alt+2',
      'Ctrl+Alt+3',
    ]) {
      expect(shortcuts).toContain(expected);
    }
    // Clipboard keys stay native.
    expect(shortcuts).not.toContain('Ctrl+C');
  });

  it('runs editing commands and reports their state', async () => {
    const registry = buildRegistry();
    const base = createEditorState(doc(p('hello')));
    const ctx = ctxFor(base.apply(base.tr.setSelection(TextSelection.create(base.doc, 1, 6))));
    const event = { key: 'b', ctrlKey: true, metaKey: false, altKey: false, shiftKey: false };
    const bold = registry.findByEvent(event, 'windows')!;
    expect(bold.id).toBe('format.bold');
    await registry.execute(bold.id, ctx);
    expect(registry.isChecked('format.bold', ctx)).toBe(true);
    expect(registry.isEnabled('edit.undo', ctx)).toBe(true);
    await registry.execute('edit.undo', ctx);
    expect(registry.isChecked('format.bold', ctx)).toBe(false);

    const heading = registry.findByEvent({ ...event, key: '2', altKey: true }, 'windows')!;
    await registry.execute(heading.id, ctx);
    expect(ctx.editor.state.doc.firstChild!.attrs.style).toBe('Heading2');
    expect(registry.isChecked('format.style.Heading2', ctx)).toBe(true);

    await registry.execute('format.align.center', ctx);
    expect(registry.isChecked('format.align.center', ctx)).toBe(true);
    expect(registry.isEnabled('table.delete', ctx)).toBe(false);
  });
});

describe('schema', () => {
  it('parses pasted HTML with Word-style formatting', () => {
    const html =
      '<h2 style="text-align:center">Title</h2>' +
      '<p style="margin-left:36pt">' +
      '<b>bold</b><span style="font-family:\'Times New Roman\', serif;font-size:14pt;color:rgb(255, 0, 0)">red</span>' +
      '<span style="background-color:#ff0">hi</span><sup>2</sup><a href="https://x.example">x</a></p>' +
      '<ul><li><p>item</p></li></ul>';
    const el = document.createElement('div');
    el.innerHTML = html;
    const parsed = DOMParser.fromSchema(schema).parse(el);
    expect(parsed.toJSON()).toEqual(
      doc(
        pa({ style: 'Heading2', align: 'center' }, 'Title'),
        pa(
          { indentLeft: 36 },
          m('bold', 'bold'),
          m(
            ['font_family', { family: 'Times New Roman' }],
            ['font_size', { size: 14 }],
            ['text_color', { color: '#FF0000' }],
            'red',
          ),
          m(['highlight', { color: '#FFFF00' }], 'hi'),
          m('superscript', '2'),
          m(['link', { href: 'https://x.example' }], 'x'),
        ),
        schema.nodes.bullet_list!.create(null, schema.nodes.list_item!.create(null, p('item'))),
      ).toJSON(),
    );
  });
});
