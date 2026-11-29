import { CommandRegistry, type Command as AppCommand } from '@workdeck/core';
import { selectAll } from 'prosemirror-commands';
import { redo, redoDepth, undo, undoDepth } from 'prosemirror-history';
import type { Command, EditorState, Transaction } from 'prosemirror-state';
import {
  addColumnAfter,
  addColumnBefore,
  addRowAfter,
  addRowBefore,
  deleteColumn,
  deleteRow,
  deleteTable,
  isInTable,
  mergeCells,
  splitCell,
} from 'prosemirror-tables';
import {
  alignmentAt,
  clearFormatting,
  decreaseIndent,
  increaseIndent,
  insertPageBreak,
  isMarkActive,
  listAround,
  setAlignment,
  setParagraphStyle,
  stepFontSize,
  styleAt,
  toggleBold,
  toggleItalic,
  toggleList,
  toggleStrike,
  toggleSubscript,
  toggleSuperscript,
  toggleUnderline,
  insertTableOfContents,
  updateTableOfContents,
} from './commands';
import { addComment, deleteAllComments, deleteComment, gotoComment } from './comments';
import { insertFootnote } from './footnotes';
import type { MergeData } from './mailmerge';
import {
  acceptAllChanges,
  acceptChange,
  gotoChange,
  isTracking,
  rejectAllChanges,
  rejectChange,
  toggleTrackChanges,
} from './track';
import { schema, type Alignment } from './schema';
import { PARAGRAPH_STYLES } from './styles';

/** What commands need from the editor; an EditorView satisfies it. */
export interface EditorLike {
  state: EditorState;
  dispatch(tr: Transaction): void;
  focus(): void;
}

/** Context passed to every Writer command. */
export interface WriterCtx {
  editor: EditorLike | null;
  save(saveAs: boolean): void;
  print(): void;
  openBackstage(page?: string): void;
  openPalette(): void;
  openFind(mode: 'find' | 'replace'): void;
  openWordCount(): void;
  openHeaderFooter(focus: 'header' | 'footer' | 'pageNumber'): void;
  /** The page a document position is on (1-based). */
  pageOf(pos: number): number;
  openLink(): void;
  pickPicture(): void;
  openTableDialog(): void;
  spellcheck: boolean;
  setSpellcheck(on: boolean): void;
  zoom: number;
  setZoom(zoom: number): void;
  /** Author name for new comments. */
  userName: string;
  showComments: boolean;
  setShowComments(on: boolean): void;
  /** Puts the cursor in the text of the footnote referenced at `pos`. */
  editFootnote(pos: number): void;
  /** Whether the app has an assistant, and its pane. */
  hasAssistant: boolean;
  showAssistant: boolean;
  setShowAssistant(on: boolean): void;
  /** Mail merge recipients, once a list has been chosen. */
  mergeData: MergeData | null;
  pickRecipients(): void;
  /** The record shown in place of the fields (0-based), or null when not previewing. */
  previewRecord: number | null;
  setPreviewRecord(record: number | null): void;
  /** Saves one filled-in copy of the document per recipient as a new file. */
  finishMerge(): void;
  canExport: boolean;
}

/** Runs a ProseMirror command against the editor and gives focus back to the text. */
export function run(ctx: WriterCtx, command: Command): boolean {
  const editor = ctx.editor;
  if (!editor) return false;
  const ok = command(editor.state, editor.dispatch.bind(editor));
  editor.focus();
  return ok;
}

const can = (ctx: WriterCtx, command: Command) => !!ctx.editor && command(ctx.editor.state);

function clipboard(action: 'cut' | 'copy' | 'paste'): (ctx: WriterCtx) => void {
  return (ctx) => {
    ctx.editor?.focus();
    if (document.execCommand(action) || action !== 'paste') return;
    // Browsers block execCommand('paste'); read the clipboard instead.
    void navigator.clipboard?.readText?.().then((text) => {
      const editor = ctx.editor;
      if (editor && text) editor.dispatch(editor.state.tr.insertText(text).scrollIntoView());
    });
  };
}

export function buildRegistry(): CommandRegistry<WriterCtx> {
  const registry = new CommandRegistry<WriterCtx>();
  const pm = (
    id: string,
    label: string,
    command: Command,
    options: Partial<AppCommand<WriterCtx>> = {},
  ): AppCommand<WriterCtx> => ({
    id,
    label,
    run: (ctx) => run(ctx, command),
    isEnabled: (ctx) => !!ctx.editor,
    ...options,
  });
  const mark = (
    id: string,
    label: string,
    command: Command,
    type: keyof typeof schema.marks,
    shortcut?: string,
  ) =>
    pm(id, label, command, {
      shortcut,
      isChecked: (ctx) => !!ctx.editor && isMarkActive(ctx.editor.state, schema.marks[type]!),
    });
  const align = (value: Alignment, label: string, shortcut: string) =>
    pm(`format.align.${value}`, label, setAlignment(value), {
      shortcut,
      isChecked: (ctx) => !!ctx.editor && alignmentAt(ctx.editor.state) === value,
    });
  const table = (id: string, label: string, command: Command) =>
    pm(id, label, command, { isEnabled: (ctx) => can(ctx, command), keywords: ['table'] });

  const commands: AppCommand<WriterCtx>[] = [
    { id: 'file.save', label: 'Save', shortcut: 'Mod+S', run: (ctx) => ctx.save(false) },
    { id: 'file.saveAs', label: 'Save As', shortcut: 'F12', run: (ctx) => ctx.save(true) },
    { id: 'file.print', label: 'Print', shortcut: 'Mod+P', run: (ctx) => ctx.print() },
    {
      id: 'file.exportPdf',
      label: 'Export as PDF',
      keywords: ['pdf', 'export'],
      run: (ctx) => ctx.print(),
    },
    { id: 'app.file', label: 'File', run: (ctx) => ctx.openBackstage() },
    {
      id: 'file.info',
      label: 'Document Info',
      keywords: ['properties'],
      run: (ctx) => ctx.openBackstage('info'),
    },
    {
      id: 'app.search',
      label: 'Search Commands',
      shortcut: 'Alt+Q',
      run: (ctx) => ctx.openPalette(),
    },
    pm('edit.undo', 'Undo', undo, {
      shortcut: 'Mod+Z',
      isEnabled: (ctx) => !!ctx.editor && undoDepth(ctx.editor.state) > 0,
    }),
    pm('edit.redo', 'Redo', redo, {
      shortcut: 'Mod+Y',
      isEnabled: (ctx) => !!ctx.editor && redoDepth(ctx.editor.state) > 0,
    }),
    // Clipboard keys stay native (no shortcut binding) so copy/paste keeps rich content.
    { id: 'edit.cut', label: 'Cut', keywords: ['ctrl+x'], run: clipboard('cut') },
    { id: 'edit.copy', label: 'Copy', keywords: ['ctrl+c'], run: clipboard('copy') },
    { id: 'edit.paste', label: 'Paste', keywords: ['ctrl+v'], run: clipboard('paste') },
    pm('edit.selectAll', 'Select All', selectAll),
    { id: 'edit.find', label: 'Find', shortcut: 'Mod+F', run: (ctx) => ctx.openFind('find') },
    {
      id: 'edit.replace',
      label: 'Replace',
      shortcut: 'Mod+H',
      run: (ctx) => ctx.openFind('replace'),
    },
    mark('format.bold', 'Bold', toggleBold, 'bold', 'Mod+B'),
    mark('format.italic', 'Italic', toggleItalic, 'italic', 'Mod+I'),
    mark('format.underline', 'Underline', toggleUnderline, 'underline', 'Mod+U'),
    mark('format.strike', 'Strikethrough', toggleStrike, 'strike'),
    mark('format.subscript', 'Subscript', toggleSubscript, 'subscript', 'Mod+='),
    mark('format.superscript', 'Superscript', toggleSuperscript, 'superscript', 'Mod+Shift++'),
    pm('format.grow', 'Increase Font Size', stepFontSize(1), { shortcut: 'Mod+Shift+>' }),
    pm('format.shrink', 'Decrease Font Size', stepFontSize(-1), { shortcut: 'Mod+Shift+<' }),
    pm('format.clear', 'Clear All Formatting', clearFormatting, {
      shortcut: 'Mod+Space',
      keywords: ['reset', 'plain'],
    }),
    align('left', 'Align Left', 'Mod+L'),
    align('center', 'Center', 'Mod+E'),
    align('right', 'Align Right', 'Mod+R'),
    align('justify', 'Justify', 'Mod+J'),
    pm('format.bullets', 'Bullets', toggleList(schema.nodes.bullet_list!), {
      keywords: ['list'],
      isChecked: (ctx) =>
        !!ctx.editor && listAround(ctx.editor.state)?.node.type === schema.nodes.bullet_list,
    }),
    pm('format.numbering', 'Numbering', toggleList(schema.nodes.ordered_list!), {
      keywords: ['list', 'numbered'],
      isChecked: (ctx) =>
        !!ctx.editor && listAround(ctx.editor.state)?.node.type === schema.nodes.ordered_list,
    }),
    pm('format.indent', 'Increase Indent', increaseIndent, { shortcut: 'Mod+M' }),
    pm('format.outdent', 'Decrease Indent', decreaseIndent, {
      shortcut: 'Mod+Shift+M',
      isEnabled: (ctx) => can(ctx, decreaseIndent),
    }),
    ...PARAGRAPH_STYLES.filter((style) => !style.hidden).map((style) =>
      pm(`format.style.${style.id}`, style.name, setParagraphStyle(style.id), {
        shortcut: style.id === 'Normal' ? 'Mod+Shift+N' : style.shortcut,
        keywords: ['style'],
        isChecked: (ctx) => !!ctx.editor && styleAt(ctx.editor.state) === style.id,
      }),
    ),
    {
      id: 'insert.table',
      label: 'Insert Table…',
      keywords: ['grid'],
      run: (ctx) => ctx.openTableDialog(),
    },
    {
      id: 'insert.picture',
      label: 'Pictures',
      keywords: ['image', 'photo'],
      run: (ctx) => ctx.pickPicture(),
    },
    pm('insert.pageBreak', 'Page Break', insertPageBreak, { shortcut: 'Mod+Enter' }),
    {
      id: 'insert.link',
      label: 'Link',
      shortcut: 'Mod+K',
      keywords: ['hyperlink', 'url'],
      run: (ctx) => ctx.openLink(),
    },
    {
      id: 'references.toc',
      label: 'Table of Contents',
      keywords: ['toc', 'contents', 'headings'],
      run: (ctx) => run(ctx, insertTableOfContents(ctx.pageOf)),
      isEnabled: (ctx) => !!ctx.editor,
    },
    {
      id: 'review.assistant',
      label: 'Assistant',
      keywords: ['ai', 'rewrite', 'summarize', 'improve', 'grammar', 'claude', 'ollama'],
      isEnabled: (ctx) => ctx.hasAssistant,
      isChecked: (ctx) => ctx.showAssistant,
      run: (ctx) => ctx.setShowAssistant(!ctx.showAssistant),
    },
    {
      id: 'mailings.recipients',
      label: 'Select Recipients',
      keywords: ['mail merge', 'data source', 'csv', 'contacts'],
      run: (ctx) => ctx.pickRecipients(),
    },
    {
      id: 'mailings.preview',
      label: 'Preview Results',
      keywords: ['mail merge'],
      run: (ctx) => ctx.setPreviewRecord(ctx.previewRecord === null ? 0 : null),
      isEnabled: (ctx) => !!ctx.mergeData?.records.length,
      isChecked: (ctx) => ctx.previewRecord !== null,
    },
    {
      id: 'mailings.previousRecord',
      label: 'Previous Record',
      run: (ctx) => ctx.setPreviewRecord(Math.max(0, (ctx.previewRecord ?? 0) - 1)),
      isEnabled: (ctx) => (ctx.previewRecord ?? 0) > 0,
    },
    {
      id: 'mailings.nextRecord',
      label: 'Next Record',
      run: (ctx) => ctx.setPreviewRecord((ctx.previewRecord ?? -1) + 1),
      isEnabled: (ctx) =>
        ctx.previewRecord !== null && ctx.previewRecord < (ctx.mergeData?.records.length ?? 0) - 1,
    },
    {
      id: 'mailings.finish',
      label: 'Finish & Merge',
      keywords: ['mail merge', 'merge to new document'],
      run: (ctx) => ctx.finishMerge(),
      isEnabled: (ctx) => ctx.canExport && !!ctx.mergeData?.records.length,
    },
    {
      id: 'references.updateToc',
      label: 'Update Table',
      keywords: ['toc', 'refresh contents'],
      run: (ctx) => run(ctx, updateTableOfContents(ctx.pageOf)),
      isEnabled: (ctx) => can(ctx, updateTableOfContents(ctx.pageOf)),
    },
    {
      id: 'references.footnote',
      label: 'Insert Footnote',
      shortcut: 'Mod+Alt+F',
      keywords: ['footnote', 'note', 'citation', 'reference'],
      run: (ctx) => {
        if (run(ctx, insertFootnote)) ctx.editFootnote(ctx.editor!.state.selection.from - 1);
      },
      isEnabled: (ctx) => can(ctx, insertFootnote),
    },
    {
      id: 'insert.header',
      label: 'Header',
      keywords: ['page header', 'top of page'],
      run: (ctx) => ctx.openHeaderFooter('header'),
    },
    {
      id: 'insert.footer',
      label: 'Footer',
      keywords: ['page footer', 'bottom of page'],
      run: (ctx) => ctx.openHeaderFooter('footer'),
    },
    {
      id: 'insert.pageNumber',
      label: 'Page Number',
      keywords: ['page numbers', 'numbering pages'],
      run: (ctx) => ctx.openHeaderFooter('pageNumber'),
    },
    {
      id: 'review.wordCount',
      label: 'Word Count',
      shortcut: 'Mod+Shift+G',
      run: (ctx) => ctx.openWordCount(),
    },
    {
      id: 'review.spelling',
      label: 'Check Spelling as You Type',
      shortcut: 'F7',
      keywords: ['spell', 'proofing'],
      isChecked: (ctx) => ctx.spellcheck,
      run: (ctx) => ctx.setSpellcheck(!ctx.spellcheck),
    },
    {
      id: 'review.newComment',
      label: 'New Comment',
      shortcut: 'Mod+Alt+M',
      keywords: ['comment', 'note', 'annotate'],
      run: (ctx) => {
        if (run(ctx, addComment(ctx.userName))) ctx.setShowComments(true);
      },
      isEnabled: (ctx) => can(ctx, addComment(ctx.userName)),
    },
    pm('review.deleteComment', 'Delete Comment', deleteComment(), {
      isEnabled: (ctx) => can(ctx, deleteComment()),
    }),
    pm('review.deleteAllComments', 'Delete All Comments in Document', deleteAllComments, {
      isEnabled: (ctx) => can(ctx, deleteAllComments),
    }),
    pm('review.previousComment', 'Previous Comment', gotoComment(-1), {
      isEnabled: (ctx) => can(ctx, gotoComment(-1)),
    }),
    pm('review.nextComment', 'Next Comment', gotoComment(1), {
      isEnabled: (ctx) => can(ctx, gotoComment(1)),
    }),
    pm('review.trackChanges', 'Track Changes', toggleTrackChanges, {
      shortcut: 'Mod+Shift+E',
      keywords: ['revisions', 'redline', 'record changes'],
      isChecked: (ctx) => !!ctx.editor && isTracking(ctx.editor.state),
    }),
    pm('review.accept', 'Accept', acceptChange, {
      keywords: ['accept change', 'revision'],
      isEnabled: (ctx) => can(ctx, acceptChange),
    }),
    pm('review.acceptAll', 'Accept All Changes', acceptAllChanges, {
      isEnabled: (ctx) => can(ctx, acceptAllChanges),
    }),
    pm('review.reject', 'Reject', rejectChange, {
      keywords: ['reject change', 'revision'],
      isEnabled: (ctx) => can(ctx, rejectChange),
    }),
    pm('review.rejectAll', 'Reject All Changes', rejectAllChanges, {
      isEnabled: (ctx) => can(ctx, rejectAllChanges),
    }),
    pm('review.previousChange', 'Previous Change', gotoChange(-1), {
      isEnabled: (ctx) => can(ctx, gotoChange(-1)),
    }),
    pm('review.nextChange', 'Next Change', gotoChange(1), {
      isEnabled: (ctx) => can(ctx, gotoChange(1)),
    }),
    {
      id: 'review.showComments',
      label: 'Show Comments',
      keywords: ['comments pane', 'markup'],
      isChecked: (ctx) => ctx.showComments,
      run: (ctx) => ctx.setShowComments(!ctx.showComments),
    },
    {
      id: 'view.zoomIn',
      label: 'Zoom In',
      run: (ctx) => ctx.setZoom(Math.min(500, ctx.zoom + 10)),
    },
    {
      id: 'view.zoomOut',
      label: 'Zoom Out',
      run: (ctx) => ctx.setZoom(Math.max(10, ctx.zoom - 10)),
    },
    {
      id: 'view.zoom100',
      label: '100%',
      keywords: ['zoom', 'actual size'],
      isChecked: (ctx) => ctx.zoom === 100,
      run: (ctx) => ctx.setZoom(100),
    },
    table('table.insertAbove', 'Insert Row Above', addRowBefore),
    table('table.insertBelow', 'Insert Row Below', addRowAfter),
    table('table.insertLeft', 'Insert Column Left', addColumnBefore),
    table('table.insertRight', 'Insert Column Right', addColumnAfter),
    table('table.deleteRow', 'Delete Row', deleteRow),
    table('table.deleteColumn', 'Delete Column', deleteColumn),
    table('table.delete', 'Delete Table', deleteTable),
    table('table.merge', 'Merge Cells', mergeCells),
    table('table.split', 'Split Cells', splitCell),
  ];
  for (const command of commands) registry.register(command);
  return registry;
}

export function inTable(ctx: WriterCtx): boolean {
  return !!ctx.editor && isInTable(ctx.editor.state);
}
