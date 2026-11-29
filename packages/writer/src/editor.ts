import { baseKeymap, chainCommands } from 'prosemirror-commands';
import { gapCursor } from 'prosemirror-gapcursor';
import { history, redo, undo } from 'prosemirror-history';
import {
  ellipsis,
  emDash,
  inputRules,
  smartQuotes,
  wrappingInputRule,
} from 'prosemirror-inputrules';
import { keymap } from 'prosemirror-keymap';
import type { Node } from 'prosemirror-model';
import { liftListItem, sinkListItem, splitListItem } from 'prosemirror-schema-list';
import { EditorState, type Command, type Plugin } from 'prosemirror-state';
import { columnResizing, goToNextCell, tableEditing } from 'prosemirror-tables';
import { insertHardBreak } from './commands';
import { findPlugin } from './find';
import { paginationPlugin, type PaginationOptions } from './layout/pagination';
import { schema } from './schema';
import { mergePreviewPlugin } from './mailmerge';

const insertTab: Command = (state, dispatch) => {
  if (dispatch) dispatch(state.tr.insertText('\t').scrollIntoView());
  return true;
};

/**
 * Keys ProseMirror handles itself. Formatting shortcuts (Ctrl+B, Ctrl+E…) are left to the
 * command registry so the palette, ribbon and keyboard share one code path; `Mod-Enter` is
 * removed from the base keymap because it inserts a page break in Writer.
 */
function editingKeymap(): Plugin[] {
  const base = { ...baseKeymap };
  delete base['Mod-Enter'];
  const item = schema.nodes.list_item!;
  return [
    keymap({
      Enter: splitListItem(item),
      Tab: chainCommands(goToNextCell(1), sinkListItem(item), insertTab),
      'Shift-Tab': chainCommands(goToNextCell(-1), liftListItem(item)),
      'Shift-Enter': insertHardBreak,
      // Native contenteditable undo would bypass the history; keep these here too.
      'Mod-z': undo,
      'Mod-y': redo,
      'Mod-Shift-z': redo,
    }),
    keymap(base),
  ];
}

function rules(): Plugin {
  return inputRules({
    rules: [
      ...smartQuotes,
      ellipsis,
      emDash,
      wrappingInputRule(/^\s*([-+*])\s$/, schema.nodes.bullet_list!),
      wrappingInputRule(
        /^(\d+)\.\s$/,
        schema.nodes.ordered_list!,
        (match) => ({ order: Number(match[1]) }),
        (match, node) => node.childCount + (node.attrs.order as number) === Number(match[1]),
      ),
    ],
  });
}

export interface EditorSetup {
  pagination?: PaginationOptions;
}

export function createPlugins(setup: EditorSetup = {}): Plugin[] {
  const plugins = [
    rules(),
    ...editingKeymap(),
    history(),
    columnResizing(),
    tableEditing(),
    gapCursor(),
    findPlugin(),
    mergePreviewPlugin(),
  ];
  if (setup.pagination) plugins.push(paginationPlugin(setup.pagination));
  return plugins;
}

export function createEditorState(doc: Node, setup: EditorSetup = {}): EditorState {
  return EditorState.create({ doc, plugins: createPlugins(setup) });
}
