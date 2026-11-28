import { useEffect, useMemo, useState, type CSSProperties } from 'react';
import { CommandRegistry, UndoManager, type Command, type Platform } from '@workdeck/core';
import {
  Backstage,
  BACKSTAGE_DEFAULTS,
  BACKSTAGE_PAGE_ORDER,
  type BackstagePage,
} from '../Backstage';
import { CommandPalette } from '../CommandPalette';
import { CommandProvider } from '../commands';
import { Button } from '../primitives/Button';
import { Dialog } from '../primitives/Dialog';
import { Checkbox, NumberField, Select } from '../primitives/fields';
import { Tabs } from '../primitives/Tabs';
import { QuickAccessToolbar } from '../QuickAccessToolbar';
import { Ribbon } from '../ribbon/Ribbon';
import type { RibbonDefinition } from '../ribbon/types';
import { StatusBar, StatusBarItem } from '../StatusBar';
import { applyTheme, type ThemeSetting } from '../theme';
import { TitleBar } from '../TitleBar';

interface Format {
  bold: boolean;
  italic: boolean;
  underline: boolean;
  strike: boolean;
  align: 'left' | 'center' | 'right' | 'justify';
  font: string;
  size: number;
  color: string | null;
  highlight: string | null;
  style: string;
}

interface DemoCtx {
  format: Format;
  setFormat(patch: Partial<Format>): void;
  undo: UndoManager;
  tableSelected: boolean;
  setTableSelected(value: boolean): void;
  ruler: boolean;
  setRuler(value: boolean): void;
  openPalette(): void;
  openBackstage(): void;
  openFontDialog(): void;
  log(message: string): void;
}

const FONTS = ['Inter', 'Georgia', 'Arial', 'Courier New', 'Segoe UI', 'Times New Roman'];
const SIZES = ['8', '9', '10', '11', '12', '14', '16', '18', '20', '24', '28', '36', '48', '72'];
const STYLES = ['Normal', 'No Spacing', 'Heading 1', 'Heading 2', 'Title', 'Subtitle', 'Quote'];

function buildRegistry(): CommandRegistry<DemoCtx> {
  const registry = new CommandRegistry<DemoCtx>();
  const toggle = (
    id: string,
    label: string,
    key: keyof Format,
    shortcut?: string,
  ): Command<DemoCtx> => ({
    id,
    label,
    shortcut,
    isChecked: (ctx) => !!ctx.format[key],
    run: (ctx) => {
      const before = ctx.format[key];
      ctx.setFormat({ [key]: !before });
      ctx.undo.push({
        label,
        undo: () => ctx.setFormat({ [key]: before }),
        redo: () => ctx.setFormat({ [key]: !before }),
      });
    },
  });
  const action = (
    id: string,
    label: string,
    shortcut?: string,
    keywords?: string[],
  ): Command<DemoCtx> => ({
    id,
    label,
    shortcut,
    keywords,
    run: (ctx) => ctx.log(label),
  });
  const align = (value: Format['align'], label: string, shortcut: string): Command<DemoCtx> => ({
    id: `format.align.${value}`,
    label,
    shortcut,
    isChecked: (ctx) => ctx.format.align === value,
    run: (ctx) => ctx.setFormat({ align: value }),
  });
  const commands: Command<DemoCtx>[] = [
    {
      id: 'file.save',
      label: 'Save',
      shortcut: 'Mod+S',
      run: (ctx) => ctx.log('Saved'),
    },
    {
      id: 'edit.undo',
      label: 'Undo',
      shortcut: 'Mod+Z',
      isEnabled: (ctx) => ctx.undo.canUndo,
      run: (ctx) => void ctx.undo.undo(),
    },
    {
      id: 'edit.redo',
      label: 'Redo',
      shortcut: 'Mod+Y',
      isEnabled: (ctx) => ctx.undo.canRedo,
      run: (ctx) => void ctx.undo.redo(),
    },
    action('file.new', 'New Document', 'Mod+N'),
    action('file.open', 'Open', 'Mod+O'),
    action('file.print', 'Print', 'Mod+P'),
    {
      id: 'app.search',
      label: 'Search Commands',
      shortcut: 'Alt+Q',
      run: (ctx) => ctx.openPalette(),
    },
    { id: 'app.file', label: 'File', run: (ctx) => ctx.openBackstage() },
    action('edit.cut', 'Cut', 'Mod+X'),
    action('edit.copy', 'Copy', 'Mod+C'),
    action('edit.paste', 'Paste', 'Mod+V'),
    action('edit.pasteText', 'Keep Text Only'),
    action('edit.formatPainter', 'Format Painter', 'Mod+Shift+C'),
    toggle('format.bold', 'Bold', 'bold', 'Mod+B'),
    toggle('format.italic', 'Italic', 'italic', 'Mod+I'),
    toggle('format.underline', 'Underline', 'underline', 'Mod+U'),
    toggle('format.strike', 'Strikethrough', 'strike'),
    action('format.subscript', 'Subscript', 'Mod+='),
    action('format.superscript', 'Superscript', 'Mod+Shift+='),
    action('format.grow', 'Increase Font Size', 'Mod+]'),
    action('format.shrink', 'Decrease Font Size', 'Mod+['),
    {
      id: 'format.clear',
      label: 'Clear All Formatting',
      keywords: ['reset', 'plain'],
      run: (ctx) =>
        ctx.setFormat({ bold: false, italic: false, underline: false, strike: false, color: null }),
    },
    align('left', 'Align Left', 'Mod+L'),
    align('center', 'Center', 'Mod+E'),
    align('right', 'Align Right', 'Mod+R'),
    align('justify', 'Justify', 'Mod+J'),
    action('format.bullets', 'Bullets'),
    action('format.numbering', 'Numbering'),
    action('format.indent', 'Increase Indent'),
    action('format.outdent', 'Decrease Indent'),
    action('format.lineSpacing', 'Line and Paragraph Spacing'),
    action('format.showMarks', 'Show/Hide ¶', 'Mod+Shift+8'),
    {
      id: 'format.fontDialog',
      label: 'Font…',
      shortcut: 'Mod+D',
      run: (ctx) => ctx.openFontDialog(),
    },
    action('format.paragraphDialog', 'Paragraph…'),
    action('edit.find', 'Find', 'Mod+F'),
    action('edit.replace', 'Replace', 'Mod+H'),
    action('edit.selectAll', 'Select All', 'Mod+A'),
    action('insert.table', 'Table', undefined, ['grid']),
    action('insert.picture', 'Pictures', undefined, ['image', 'photo']),
    action('insert.shapes', 'Shapes'),
    action('insert.chart', 'Chart', undefined, ['graph']),
    action('insert.link', 'Link', 'Mod+K', ['hyperlink', 'url']),
    action('insert.comment', 'New Comment', 'Mod+Alt+M'),
    action('insert.header', 'Header'),
    action('insert.footer', 'Footer'),
    action('insert.pageNumber', 'Page Number'),
    action('insert.textBox', 'Text Box'),
    action('insert.symbol', 'Symbol'),
    action('insert.equation', 'Equation', 'Alt+='),
    action('layout.margins', 'Margins'),
    action('layout.orientation', 'Orientation'),
    action('layout.size', 'Size'),
    action('layout.columns', 'Columns'),
    action('layout.breaks', 'Breaks'),
    action('layout.pageSetup', 'Page Setup…'),
    action('review.spelling', 'Spelling & Grammar', 'F7'),
    action('review.wordCount', 'Word Count', 'Mod+Shift+G'),
    action('review.newComment', 'New Comment'),
    action('review.trackChanges', 'Track Changes', 'Mod+Shift+E'),
    action('review.accept', 'Accept'),
    action('review.reject', 'Reject'),
    action('view.read', 'Read Mode'),
    action('view.print', 'Print Layout'),
    action('view.web', 'Web Layout'),
    {
      id: 'view.ruler',
      label: 'Ruler',
      isChecked: (ctx) => ctx.ruler,
      run: (ctx) => ctx.setRuler(!ctx.ruler),
    },
    action('view.gridlines', 'Gridlines'),
    action('view.zoom', 'Zoom…'),
    action('view.newWindow', 'New Window'),
    {
      id: 'demo.toggleTable',
      label: 'Select a Table (demo)',
      isChecked: (ctx) => ctx.tableSelected,
      run: (ctx) => ctx.setTableSelected(!ctx.tableSelected),
    },
    action('table.headerRow', 'Header Row'),
    action('table.bandedRows', 'Banded Rows'),
    action('table.shading', 'Shading'),
    action('table.borders', 'Borders'),
    action('table.insertAbove', 'Insert Above'),
    action('table.insertBelow', 'Insert Below'),
    action('table.delete', 'Delete Table'),
  ];
  for (const command of commands) registry.register(command);
  return registry;
}

function demoRibbon(ctx: DemoCtx): RibbonDefinition {
  const { format, setFormat } = ctx;
  const styleItems = STYLES.map((name) => ({
    id: name,
    label: name,
    preview: (
      <span className={`wd-demo-style wd-demo-style--${name.replace(/\s+/g, '-').toLowerCase()}`}>
        AaBbCc
        <br />
        {name}
      </span>
    ),
    onSelect: () => setFormat({ style: name }),
  }));
  return {
    fileTab: { onOpen: ctx.openBackstage },
    tabs: [
      {
        id: 'home',
        label: 'Home',
        keytip: 'H',
        groups: [
          {
            id: 'clipboard',
            label: 'Clipboard',
            icon: 'paste',
            dialogLauncher: 'format.paragraphDialog',
            priority: 2,
            controls: [
              {
                type: 'split',
                id: 'paste',
                command: 'edit.paste',
                icon: 'paste',
                size: 'large',
                keytip: 'V',
                items: [
                  { id: 'paste-keep', command: 'edit.paste', label: 'Keep Source Formatting' },
                  { id: 'paste-text', command: 'edit.pasteText' },
                ],
              },
              { type: 'button', id: 'cut', command: 'edit.cut', icon: 'cut', keytip: 'X' },
              { type: 'button', id: 'copy', command: 'edit.copy', icon: 'copy', keytip: 'C' },
              {
                type: 'button',
                id: 'painter',
                command: 'edit.formatPainter',
                icon: 'formatPainter',
                keytip: 'FP',
                description: 'Copy formatting from one place and apply it to another.',
              },
            ],
          },
          {
            id: 'font',
            label: 'Font',
            icon: 'fontColor',
            dialogLauncher: 'format.fontDialog',
            priority: 5,
            controls: [
              {
                type: 'row',
                id: 'font-row1',
                controls: [
                  {
                    type: 'combo',
                    id: 'font-name',
                    label: 'Font',
                    keytip: 'FF',
                    value: format.font,
                    options: FONTS,
                    width: 130,
                    onChange: (font) => setFormat({ font }),
                    renderOption: (font) => <span style={{ fontFamily: font }}>{font}</span>,
                  },
                  {
                    type: 'combo',
                    id: 'font-size',
                    label: 'Font Size',
                    keytip: 'FS',
                    value: String(format.size),
                    options: SIZES,
                    width: 52,
                    onChange: (v) => {
                      const size = parseFloat(v);
                      if (size >= 1 && size <= 1638) setFormat({ size });
                    },
                  },
                  {
                    type: 'button',
                    id: 'grow',
                    command: 'format.grow',
                    icon: 'growFont',
                    keytip: 'FG',
                  },
                  {
                    type: 'button',
                    id: 'shrink',
                    command: 'format.shrink',
                    icon: 'shrinkFont',
                    keytip: 'FK',
                  },
                  {
                    type: 'button',
                    id: 'clear',
                    command: 'format.clear',
                    icon: 'clearFormat',
                    keytip: 'E',
                  },
                ],
              },
              {
                type: 'row',
                id: 'font-row2',
                controls: [
                  {
                    type: 'toggle',
                    id: 'bold',
                    command: 'format.bold',
                    icon: 'bold',
                    keytip: '1',
                    description: 'Make your text bold.',
                  },
                  {
                    type: 'toggle',
                    id: 'italic',
                    command: 'format.italic',
                    icon: 'italic',
                    keytip: '2',
                  },
                  {
                    type: 'toggle',
                    id: 'underline',
                    command: 'format.underline',
                    icon: 'underline',
                    keytip: '3',
                  },
                  {
                    type: 'toggle',
                    id: 'strike',
                    command: 'format.strike',
                    icon: 'strikethrough',
                    keytip: '4',
                  },
                  {
                    type: 'button',
                    id: 'sub',
                    command: 'format.subscript',
                    icon: 'subscript',
                    keytip: '5',
                  },
                  {
                    type: 'button',
                    id: 'sup',
                    command: 'format.superscript',
                    icon: 'superscript',
                    keytip: '6',
                  },
                  {
                    type: 'color',
                    id: 'highlight',
                    label: 'Text Highlight Color',
                    icon: 'highlight',
                    keytip: 'I',
                    value: format.highlight ?? '#FDD835',
                    automaticLabel: 'No Color',
                    onChange: (highlight) => setFormat({ highlight }),
                  },
                  {
                    type: 'color',
                    id: 'font-color',
                    label: 'Font Color',
                    icon: 'fontColor',
                    keytip: 'FC',
                    value: format.color,
                    onChange: (color) => setFormat({ color }),
                    onMoreColors: () => ctx.log('More colors…'),
                  },
                ],
              },
            ],
          },
          {
            id: 'paragraph',
            label: 'Paragraph',
            icon: 'alignLeft',
            dialogLauncher: 'format.paragraphDialog',
            priority: 4,
            controls: [
              {
                type: 'row',
                id: 'para-row1',
                controls: [
                  {
                    type: 'split',
                    id: 'bullets',
                    command: 'format.bullets',
                    icon: 'bulletList',
                    keytip: 'U',
                    items: [
                      { id: 'b-disc', label: 'Disc', onSelect: () => ctx.log('Disc bullets') },
                      {
                        id: 'b-square',
                        label: 'Square',
                        onSelect: () => ctx.log('Square bullets'),
                      },
                      { type: 'separator' },
                      {
                        id: 'b-define',
                        label: 'Define New Bullet…',
                        onSelect: () => ctx.log('Define'),
                      },
                    ],
                  },
                  {
                    type: 'split',
                    id: 'numbering',
                    command: 'format.numbering',
                    icon: 'numberList',
                    keytip: 'N',
                    items: [
                      { id: 'n-123', label: '1. 2. 3.', onSelect: () => ctx.log('1 2 3') },
                      { id: 'n-abc', label: 'a) b) c)', onSelect: () => ctx.log('a b c') },
                    ],
                  },
                  {
                    type: 'button',
                    id: 'outdent',
                    command: 'format.outdent',
                    icon: 'outdent',
                    keytip: 'AO',
                  },
                  {
                    type: 'button',
                    id: 'indent',
                    command: 'format.indent',
                    icon: 'indent',
                    keytip: 'AI',
                  },
                  {
                    type: 'button',
                    id: 'marks',
                    command: 'format.showMarks',
                    icon: 'pilcrow',
                    keytip: '8',
                  },
                ],
              },
              {
                type: 'row',
                id: 'para-row2',
                controls: [
                  {
                    type: 'toggle',
                    id: 'al',
                    command: 'format.align.left',
                    icon: 'alignLeft',
                    keytip: 'AL',
                  },
                  {
                    type: 'toggle',
                    id: 'ac',
                    command: 'format.align.center',
                    icon: 'alignCenter',
                    keytip: 'AC',
                  },
                  {
                    type: 'toggle',
                    id: 'ar',
                    command: 'format.align.right',
                    icon: 'alignRight',
                    keytip: 'AR',
                  },
                  {
                    type: 'toggle',
                    id: 'aj',
                    command: 'format.align.justify',
                    icon: 'justify',
                    keytip: 'AJ',
                  },
                  {
                    type: 'menu',
                    id: 'spacing',
                    label: 'Line and Paragraph Spacing',
                    icon: 'lineSpacing',
                    keytip: 'K',
                    size: 'small',
                    items: ['1.0', '1.15', '1.5', '2.0', '2.5', '3.0'].map((v) => ({
                      id: `ls-${v}`,
                      label: v,
                      onSelect: () => ctx.log(`Line spacing ${v}`),
                    })),
                  },
                ],
              },
            ],
          },
          {
            id: 'styles',
            label: 'Styles',
            icon: 'styles',
            priority: 1,
            controls: [
              {
                type: 'gallery',
                id: 'styles-gallery',
                label: 'Styles',
                keytip: 'L',
                items: styleItems,
                selected: format.style,
                columns: 5,
                itemWidth: 68,
                menuItems: [
                  {
                    id: 'create-style',
                    label: 'Create a Style',
                    onSelect: () => ctx.log('Create style'),
                  },
                  { id: 'clear-style', command: 'format.clear' },
                ],
              },
            ],
          },
          {
            id: 'editing',
            label: 'Editing',
            icon: 'find',
            priority: 0,
            controls: [
              {
                type: 'split',
                id: 'find',
                command: 'edit.find',
                icon: 'find',
                keytip: 'FD',
                items: [
                  {
                    id: 'find-adv',
                    label: 'Advanced Find…',
                    onSelect: () => ctx.log('Advanced find'),
                  },
                  {
                    id: 'goto',
                    label: 'Go To…',
                    shortcut: 'Ctrl+G',
                    onSelect: () => ctx.log('Go to'),
                  },
                ],
              },
              {
                type: 'button',
                id: 'replace',
                command: 'edit.replace',
                icon: 'replace',
                keytip: 'R',
              },
              {
                type: 'menu',
                id: 'select',
                label: 'Select',
                icon: 'select',
                keytip: 'SL',
                items: [
                  { id: 'sel-all', command: 'edit.selectAll' },
                  {
                    id: 'sel-more',
                    label: 'Select Objects',
                    items: [
                      {
                        id: 'sel-shapes',
                        label: 'Shapes',
                        onSelect: () => ctx.log('Select shapes'),
                      },
                      {
                        id: 'sel-text',
                        label: 'Text with Similar Formatting',
                        onSelect: () => ctx.log('Similar'),
                      },
                    ],
                  },
                ],
              },
            ],
          },
        ],
      },
      {
        id: 'insert',
        label: 'Insert',
        keytip: 'N',
        groups: [
          {
            id: 'tables',
            label: 'Tables',
            controls: [
              {
                type: 'button',
                id: 'ins-table',
                command: 'insert.table',
                icon: 'table',
                size: 'large',
                keytip: 'T',
              },
            ],
          },
          {
            id: 'illustrations',
            label: 'Illustrations',
            icon: 'picture',
            controls: [
              {
                type: 'button',
                id: 'ins-pic',
                command: 'insert.picture',
                icon: 'picture',
                size: 'large',
                keytip: 'P',
              },
              {
                type: 'button',
                id: 'ins-shapes',
                command: 'insert.shapes',
                icon: 'shapes',
                size: 'large',
                keytip: 'SH',
              },
              {
                type: 'button',
                id: 'ins-chart',
                command: 'insert.chart',
                icon: 'chart',
                size: 'large',
                keytip: 'C',
              },
            ],
          },
          {
            id: 'links',
            label: 'Links',
            controls: [
              {
                type: 'button',
                id: 'ins-link',
                command: 'insert.link',
                icon: 'link',
                size: 'large',
                keytip: 'I',
              },
            ],
          },
          {
            id: 'comments',
            label: 'Comments',
            controls: [
              {
                type: 'button',
                id: 'ins-comment',
                command: 'insert.comment',
                icon: 'comment',
                size: 'large',
                keytip: 'L',
              },
            ],
          },
          {
            id: 'header-footer',
            label: 'Header & Footer',
            icon: 'header',
            controls: [
              {
                type: 'button',
                id: 'ins-header',
                command: 'insert.header',
                icon: 'header',
                keytip: 'H',
              },
              {
                type: 'button',
                id: 'ins-footer',
                command: 'insert.footer',
                icon: 'footer',
                keytip: 'O',
              },
              {
                type: 'button',
                id: 'ins-pagenum',
                command: 'insert.pageNumber',
                icon: 'pageNumber',
                keytip: 'NU',
              },
            ],
          },
          {
            id: 'text',
            label: 'Text',
            icon: 'textBox',
            controls: [
              {
                type: 'button',
                id: 'ins-textbox',
                command: 'insert.textBox',
                icon: 'textBox',
                size: 'large',
                keytip: 'X',
              },
            ],
          },
          {
            id: 'symbols',
            label: 'Symbols',
            icon: 'symbol',
            controls: [
              {
                type: 'button',
                id: 'ins-eq',
                command: 'insert.equation',
                icon: 'equation',
                keytip: 'E',
              },
              {
                type: 'button',
                id: 'ins-sym',
                command: 'insert.symbol',
                icon: 'symbol',
                keytip: 'U',
              },
            ],
          },
        ],
      },
      {
        id: 'layout',
        label: 'Layout',
        keytip: 'P',
        groups: [
          {
            id: 'page-setup',
            label: 'Page Setup',
            icon: 'pageSize',
            dialogLauncher: 'layout.pageSetup',
            controls: [
              {
                type: 'button',
                id: 'margins',
                command: 'layout.margins',
                icon: 'margins',
                size: 'large',
                keytip: 'M',
              },
              {
                type: 'button',
                id: 'orient',
                command: 'layout.orientation',
                icon: 'orientation',
                size: 'large',
                keytip: 'O',
              },
              {
                type: 'button',
                id: 'psize',
                command: 'layout.size',
                icon: 'pageSize',
                size: 'large',
                keytip: 'SZ',
              },
              {
                type: 'button',
                id: 'cols',
                command: 'layout.columns',
                icon: 'columns',
                size: 'large',
                keytip: 'J',
              },
              { type: 'separator', id: 'ps-sep' },
              {
                type: 'button',
                id: 'breaks',
                command: 'layout.breaks',
                icon: 'breaks',
                keytip: 'B',
              },
            ],
          },
        ],
      },
      {
        id: 'review',
        label: 'Review',
        keytip: 'R',
        groups: [
          {
            id: 'proofing',
            label: 'Proofing',
            icon: 'spelling',
            controls: [
              {
                type: 'button',
                id: 'spell',
                command: 'review.spelling',
                icon: 'spelling',
                size: 'large',
                keytip: 'S',
              },
              {
                type: 'button',
                id: 'wc',
                command: 'review.wordCount',
                icon: 'wordCount',
                keytip: 'W',
              },
            ],
          },
          {
            id: 'rv-comments',
            label: 'Comments',
            controls: [
              {
                type: 'button',
                id: 'rv-new',
                command: 'review.newComment',
                icon: 'comment',
                size: 'large',
                keytip: 'C',
              },
            ],
          },
          {
            id: 'tracking',
            label: 'Tracking',
            icon: 'trackChanges',
            controls: [
              {
                type: 'button',
                id: 'track',
                command: 'review.trackChanges',
                icon: 'trackChanges',
                size: 'large',
                keytip: 'G',
              },
            ],
          },
          {
            id: 'changes',
            label: 'Changes',
            icon: 'accept',
            controls: [
              {
                type: 'button',
                id: 'accept',
                command: 'review.accept',
                icon: 'accept',
                size: 'large',
                keytip: 'A',
              },
              {
                type: 'button',
                id: 'reject',
                command: 'review.reject',
                icon: 'reject',
                size: 'large',
                keytip: 'J',
              },
            ],
          },
        ],
      },
      {
        id: 'view',
        label: 'View',
        keytip: 'W',
        groups: [
          {
            id: 'views',
            label: 'Views',
            icon: 'printLayout',
            controls: [
              {
                type: 'button',
                id: 'v-read',
                command: 'view.read',
                icon: 'readMode',
                size: 'large',
                keytip: 'F',
              },
              {
                type: 'button',
                id: 'v-print',
                command: 'view.print',
                icon: 'printLayout',
                size: 'large',
                keytip: 'P',
              },
              {
                type: 'button',
                id: 'v-web',
                command: 'view.web',
                icon: 'webLayout',
                size: 'large',
                keytip: 'L',
              },
            ],
          },
          {
            id: 'show',
            label: 'Show',
            icon: 'ruler',
            controls: [
              { type: 'toggle', id: 'ruler', command: 'view.ruler', icon: 'ruler', keytip: 'R' },
              {
                type: 'toggle',
                id: 'grid',
                command: 'view.gridlines',
                icon: 'gridlines',
                keytip: 'G',
              },
              {
                type: 'toggle',
                id: 'demo-table',
                command: 'demo.toggleTable',
                icon: 'table',
                keytip: 'T',
              },
            ],
          },
          {
            id: 'zoom',
            label: 'Zoom',
            icon: 'zoom',
            controls: [
              {
                type: 'button',
                id: 'zoom',
                command: 'view.zoom',
                icon: 'zoom',
                size: 'large',
                keytip: 'Q',
              },
            ],
          },
          {
            id: 'window',
            label: 'Window',
            icon: 'window',
            controls: [
              {
                type: 'button',
                id: 'new-window',
                command: 'view.newWindow',
                icon: 'newWindow',
                size: 'large',
                keytip: 'N',
              },
            ],
          },
        ],
      },
      {
        id: 'table-design',
        label: 'Table Design',
        keytip: 'JT',
        visible: ctx.tableSelected,
        contextual: { id: 'table', label: 'Table', color: 'var(--wd-ctx-table)' },
        groups: [
          {
            id: 'style-options',
            label: 'Table Style Options',
            controls: [
              { type: 'toggle', id: 't-header', command: 'table.headerRow', icon: 'table' },
              { type: 'toggle', id: 't-banded', command: 'table.bandedRows', icon: 'gridlines' },
            ],
          },
          {
            id: 'table-styles',
            label: 'Table Styles',
            controls: [
              {
                type: 'color',
                id: 't-shading',
                label: 'Shading',
                icon: 'shading',
                value: null,
                onChange: () => ctx.log('Shading'),
              },
              {
                type: 'button',
                id: 't-borders',
                command: 'table.borders',
                icon: 'borders',
                size: 'large',
              },
            ],
          },
        ],
      },
      {
        id: 'table-layout',
        label: 'Table Layout',
        keytip: 'JL',
        visible: ctx.tableSelected,
        contextual: { id: 'table', label: 'Table', color: 'var(--wd-ctx-table)' },
        groups: [
          {
            id: 'rows-cols',
            label: 'Rows & Columns',
            controls: [
              {
                type: 'button',
                id: 't-above',
                command: 'table.insertAbove',
                icon: 'plus',
                size: 'large',
              },
              {
                type: 'button',
                id: 't-below',
                command: 'table.insertBelow',
                icon: 'plus',
                size: 'large',
              },
              {
                type: 'button',
                id: 't-delete',
                command: 'table.delete',
                icon: 'reject',
                size: 'large',
              },
            ],
          },
        ],
      },
    ],
  };
}

export interface UiDemoProps {
  platform?: Platform;
}

/**
 * A full sample window (title bar, QAT, ribbon, document, status bar, Backstage,
 * palette, a dialog) wired to a demo command registry. The desktop app mounts it to
 * exercise the kit; it is not part of any product surface.
 */
export function UiDemo({ platform }: UiDemoProps) {
  const [registry] = useState(buildRegistry);
  const [undo] = useState(() => new UndoManager());
  const [format, setFormatState] = useState<Format>({
    bold: false,
    italic: false,
    underline: false,
    strike: false,
    align: 'left',
    font: 'Inter',
    size: 11,
    color: null,
    highlight: null,
    style: 'Normal',
  });
  const [tableSelected, setTableSelected] = useState(false);
  const [ruler, setRuler] = useState(false);
  const [paletteOpen, setPaletteOpen] = useState(false);
  const [backstageOpen, setBackstageOpen] = useState(false);
  const [backstagePage, setBackstagePage] = useState('home');
  const [fontDialog, setFontDialog] = useState(false);
  const [fontTab, setFontTab] = useState('font');
  const [zoom, setZoom] = useState(100);
  const [view, setView] = useState('print');
  const [theme, setTheme] = useState<ThemeSetting>('system');
  const [qat, setQat] = useState(['file.save', 'edit.undo', 'edit.redo']);
  const [lastAction, setLastAction] = useState('Ready');
  const [revision, setRevision] = useState(0);
  useEffect(() => undo.changed.on(() => setRevision((r) => r + 1)), [undo]);

  const ctx = useMemo<DemoCtx>(
    () => ({
      format,
      setFormat: (patch) => setFormatState((f) => ({ ...f, ...patch })),
      undo,
      tableSelected,
      setTableSelected,
      ruler,
      setRuler,
      openPalette: () => setPaletteOpen(true),
      openBackstage: () => setBackstageOpen(true),
      openFontDialog: () => setFontDialog(true),
      log: setLastAction,
    }),
    [format, undo, tableSelected, ruler],
  );

  const pages: BackstagePage[] = BACKSTAGE_PAGE_ORDER.map((id) => {
    const base = { id, ...BACKSTAGE_DEFAULTS[id], separatorBefore: id === 'options' };
    if (id === 'save' || id === 'close')
      return {
        ...base,
        onSelect: () => {
          setLastAction(id === 'save' ? 'Saved' : 'Closed');
          setBackstageOpen(false);
        },
      };
    if (id === 'options')
      return {
        ...base,
        content: (
          <Select
            label="Theme"
            value={theme}
            onChange={(v) => {
              setTheme(v as ThemeSetting);
              applyTheme(v as ThemeSetting);
            }}
            options={[
              { value: 'system', label: 'Use system setting' },
              { value: 'light', label: 'Light' },
              { value: 'dark', label: 'Dark' },
              { value: 'high-contrast', label: 'High contrast' },
            ]}
          />
        ),
      };
    return { ...base, content: <p>{base.label} page content goes here.</p> };
  });

  const docStyle: CSSProperties = {
    fontFamily: format.font,
    fontSize: `${format.size}pt`,
    fontWeight: format.bold ? 700 : 400,
    fontStyle: format.italic ? 'italic' : 'normal',
    textDecoration: [format.underline && 'underline', format.strike && 'line-through']
      .filter(Boolean)
      .join(' '),
    textAlign: format.align,
    color: format.color ?? undefined,
    background: format.highlight ?? undefined,
  };

  return (
    <CommandProvider
      registry={registry}
      ctx={ctx}
      platform={platform}
      handleShortcuts
      revision={revision}
    >
      <div className="wd-app wd-demo">
        <TitleBar
          documentName="Document1"
          appName="Workdeck Writer"
          start={
            <QuickAccessToolbar
              commands={qat}
              available={[
                'file.save',
                'edit.undo',
                'edit.redo',
                'file.new',
                'file.open',
                'file.print',
                'review.spelling',
              ]}
              onChange={setQat}
            />
          }
          onOpenSearch={() => setPaletteOpen(true)}
        />
        <Ribbon definition={demoRibbon(ctx)} />
        <main className="wd-demo-doc" aria-label="Document">
          <div className="wd-demo-page" style={{ transform: `scale(${zoom / 100})` }}>
            <p style={docStyle}>
              Workdeck UI demo. Use the ribbon, press Alt for KeyTips, Ctrl+F1 to collapse the
              ribbon, or Alt+Q to search commands. Style: {format.style}.
            </p>
            <Button onClick={() => setTableSelected((t) => !t)}>
              {tableSelected ? 'Deselect table' : 'Select a table'}
            </Button>
          </div>
        </main>
        <StatusBar
          left={
            <>
              <StatusBarItem>Page 1 of 1</StatusBarItem>
              <StatusBarItem onClick={() => setLastAction('Word count')}>42 words</StatusBarItem>
              <StatusBarItem>{lastAction}</StatusBarItem>
            </>
          }
          views={{
            value: view,
            onChange: setView,
            views: [
              { id: 'read', label: 'Read Mode', icon: 'readMode' },
              { id: 'print', label: 'Print Layout', icon: 'printLayout' },
              { id: 'web', label: 'Web Layout', icon: 'webLayout' },
            ],
          }}
          zoom={{ value: zoom, onChange: setZoom }}
        />
        <Backstage
          open={backstageOpen}
          title="Workdeck Writer"
          pages={pages}
          selected={backstagePage}
          onSelect={setBackstagePage}
          onClose={() => setBackstageOpen(false)}
        />
        <CommandPalette open={paletteOpen} onClose={() => setPaletteOpen(false)} />
        <Dialog
          open={fontDialog}
          title="Font"
          onClose={() => setFontDialog(false)}
          onOk={() => setLastAction('Font applied')}
          width={420}
        >
          <Tabs
            selected={fontTab}
            onSelect={setFontTab}
            aria-label="Font settings"
            tabs={[
              {
                id: 'font',
                label: 'Font',
                content: (
                  <div className="wd-stack">
                    <Select
                      label="Font"
                      value={format.font}
                      options={FONTS.map((f) => ({ value: f, label: f }))}
                      onChange={(font) => ctx.setFormat({ font })}
                    />
                    <NumberField
                      label="Size"
                      unit="pt"
                      min={1}
                      max={1638}
                      step={1}
                      value={format.size}
                      onChange={(size) => ctx.setFormat({ size })}
                    />
                    <Checkbox
                      label="Bold"
                      checked={format.bold}
                      onChange={(bold) => ctx.setFormat({ bold })}
                    />
                    <Checkbox
                      label="Italic"
                      checked={format.italic}
                      onChange={(italic) => ctx.setFormat({ italic })}
                    />
                  </div>
                ),
              },
              { id: 'advanced', label: 'Advanced', content: <p>Character spacing settings.</p> },
            ]}
          />
        </Dialog>
      </div>
    </CommandProvider>
  );
}
