import type { GalleryItem, MenuItemDef, RibbonDefinition } from '@workdeck/ui';
import type { EditorState } from 'prosemirror-state';
import {
  FONT_SIZES,
  fontFamilyAt,
  fontSizeAt,
  lineSpacingAt,
  markAttr,
  setLineSpacing,
  setMark,
  setOrientation,
  setPage,
  setPaperSize,
  styleAt,
  insertTable,
} from './commands';
import { insertMergeField } from './mailmerge';
import { run, type WriterCtx } from './registry';
import { A4, LETTER, schema, type PageAttrs } from './schema';
import { PARAGRAPH_STYLES } from './styles';
import { TableGridPicker } from './components/TableGridPicker';

export const FONTS = [
  'Calibri',
  'Arial',
  'Cambria',
  'Consolas',
  'Courier New',
  'Georgia',
  'Segoe UI',
  'Times New Roman',
  'Verdana',
];

const LINE_SPACINGS = [1, 1.08, 1.15, 1.5, 2, 2.5, 3];

export const MARGIN_PRESETS: {
  id: string;
  label: string;
  margins: [number, number, number, number];
}[] = [
  { id: 'normal', label: 'Normal (1" all sides)', margins: [72, 72, 72, 72] },
  { id: 'narrow', label: 'Narrow (0.5")', margins: [36, 36, 36, 36] },
  { id: 'moderate', label: 'Moderate (1" / 0.75")', margins: [72, 54, 72, 54] },
  { id: 'wide', label: 'Wide (1" / 2")', margins: [72, 144, 72, 144] },
];

export const ZOOM_PRESETS = [50, 75, 100, 125, 150, 200];

export interface RibbonValues {
  highlight: string;
  color: string;
  setHighlight(color: string): void;
  setColor(color: string): void;
  inTable: boolean;
}

const fmtSize = (n: number) => String(Math.round(n * 10) / 10);

export function writerRibbon(
  ctx: WriterCtx,
  state: EditorState,
  values: RibbonValues,
): RibbonDefinition {
  const exec = (command: Parameters<typeof run>[1]) => run(ctx, command);
  const style = styleAt(state);
  const page = state.doc.attrs as PageAttrs;
  const landscape = page.pageWidth > page.pageHeight;
  const short = Math.min(page.pageWidth, page.pageHeight);
  const styleItems: GalleryItem[] = PARAGRAPH_STYLES.filter((s) => !s.hidden).map((s) => ({
    id: s.id,
    label: s.name,
    command: `format.style.${s.id}`,
    preview: (
      <span className={`wd-style-preview wd-style-preview--${s.id}`}>
        AaBbCc
        <br />
        <small>{s.name}</small>
      </span>
    ),
  }));
  const spacing = lineSpacingAt(state);
  const spacingItems: MenuItemDef[] = LINE_SPACINGS.map((v) => ({
    id: `ls-${v}`,
    label: v.toFixed(v === 1.08 || v === 1.15 ? 2 : 1),
    checked: Math.abs(spacing - v) < 0.001,
    onSelect: () => exec(setLineSpacing(v)),
  }));
  const color = markAttr(state, schema.marks.text_color!, 'color') as string | undefined;

  return {
    fileTab: { onOpen: () => ctx.openBackstage() },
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
            priority: 2,
            controls: [
              {
                type: 'button',
                id: 'paste',
                command: 'edit.paste',
                icon: 'paste',
                size: 'large',
                keytip: 'V',
              },
              { type: 'button', id: 'cut', command: 'edit.cut', icon: 'cut', keytip: 'X' },
              { type: 'button', id: 'copy', command: 'edit.copy', icon: 'copy', keytip: 'C' },
            ],
          },
          {
            id: 'font',
            label: 'Font',
            icon: 'fontColor',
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
                    value: fontFamilyAt(state),
                    options: FONTS,
                    width: 130,
                    onChange: (family) =>
                      family && exec(setMark(schema.marks.font_family!, { family })),
                    renderOption: (font) => <span style={{ fontFamily: font }}>{font}</span>,
                  },
                  {
                    type: 'combo',
                    id: 'font-size',
                    label: 'Font Size',
                    keytip: 'FS',
                    value: fmtSize(fontSizeAt(state)),
                    options: FONT_SIZES.map(String),
                    width: 52,
                    onChange: (v) => {
                      const size = Math.round(parseFloat(v) * 2) / 2;
                      if (size >= 1 && size <= 1638) {
                        exec(setMark(schema.marks.font_size!, { size }));
                      }
                    },
                  },
                  { type: 'button', id: 'grow', command: 'format.grow', icon: 'growFont' },
                  { type: 'button', id: 'shrink', command: 'format.shrink', icon: 'shrinkFont' },
                  { type: 'button', id: 'clear', command: 'format.clear', icon: 'clearFormat' },
                ],
              },
              {
                type: 'row',
                id: 'font-row2',
                controls: [
                  { type: 'toggle', id: 'bold', command: 'format.bold', icon: 'bold', keytip: '1' },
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
                    type: 'toggle',
                    id: 'sub',
                    command: 'format.subscript',
                    icon: 'subscript',
                    keytip: '5',
                  },
                  {
                    type: 'toggle',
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
                    value: values.highlight,
                    automaticLabel: 'No Color',
                    onChange: (c) => {
                      if (c) values.setHighlight(c);
                      exec(setMark(schema.marks.highlight!, c ? { color: c } : null));
                    },
                  },
                  {
                    type: 'color',
                    id: 'font-color',
                    label: 'Font Color',
                    icon: 'fontColor',
                    keytip: 'FC',
                    value: color ?? values.color,
                    onChange: (c) => {
                      if (c) values.setColor(c);
                      exec(
                        setMark(schema.marks.text_color!, c ? { color: c.toUpperCase() } : null),
                      );
                    },
                  },
                ],
              },
            ],
          },
          {
            id: 'paragraph',
            label: 'Paragraph',
            icon: 'alignLeft',
            priority: 4,
            controls: [
              {
                type: 'row',
                id: 'para-row1',
                controls: [
                  {
                    type: 'toggle',
                    id: 'bullets',
                    command: 'format.bullets',
                    icon: 'bulletList',
                    keytip: 'U',
                  },
                  {
                    type: 'toggle',
                    id: 'numbering',
                    command: 'format.numbering',
                    icon: 'numberList',
                    keytip: 'N',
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
                    items: spacingItems,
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
                selected: style,
                columns: 5,
                itemWidth: 72,
                menuItems: [{ id: 'clear-style', command: 'format.clear' }],
              },
            ],
          },
          {
            id: 'editing',
            label: 'Editing',
            icon: 'find',
            priority: 0,
            controls: [
              { type: 'button', id: 'find', command: 'edit.find', icon: 'find', keytip: 'FD' },
              {
                type: 'button',
                id: 'replace',
                command: 'edit.replace',
                icon: 'replace',
                keytip: 'R',
              },
              {
                type: 'button',
                id: 'select-all',
                command: 'edit.selectAll',
                icon: 'select',
                keytip: 'SL',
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
            id: 'pages',
            label: 'Pages',
            controls: [
              {
                type: 'button',
                id: 'ins-break',
                command: 'insert.pageBreak',
                icon: 'breaks',
                size: 'large',
                keytip: 'B',
              },
            ],
          },
          {
            id: 'tables',
            label: 'Tables',
            controls: [
              {
                type: 'menu',
                id: 'ins-table',
                label: 'Table',
                icon: 'table',
                size: 'large',
                keytip: 'T',
                items: [
                  {
                    type: 'custom',
                    id: 'table-grid',
                    render: (close) => (
                      <TableGridPicker
                        onPick={(rows, cols) => {
                          close();
                          exec(insertTable(rows, cols));
                        }}
                      />
                    ),
                  },
                  { type: 'separator' },
                  { id: 'table-dialog', command: 'insert.table' },
                ],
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
            id: 'header-footer',
            label: 'Header & Footer',
            controls: [
              {
                type: 'button',
                id: 'ins-header',
                command: 'insert.header',
                icon: 'header',
                size: 'large',
                keytip: 'H',
              },
              {
                type: 'button',
                id: 'ins-footer',
                command: 'insert.footer',
                icon: 'footer',
                size: 'large',
                keytip: 'O',
              },
              {
                type: 'button',
                id: 'ins-page-number',
                command: 'insert.pageNumber',
                icon: 'pageNumber',
                size: 'large',
                keytip: 'NU',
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
            controls: [
              {
                type: 'menu',
                id: 'margins',
                label: 'Margins',
                icon: 'margins',
                size: 'large',
                keytip: 'M',
                items: MARGIN_PRESETS.map((preset) => {
                  const [top, right, bottom, left] = preset.margins;
                  return {
                    id: `margins-${preset.id}`,
                    label: preset.label,
                    checked:
                      page.marginTop === top &&
                      page.marginRight === right &&
                      page.marginBottom === bottom &&
                      page.marginLeft === left,
                    onSelect: () =>
                      exec(
                        setPage({
                          marginTop: top,
                          marginRight: right,
                          marginBottom: bottom,
                          marginLeft: left,
                        }),
                      ),
                  };
                }),
              },
              {
                type: 'menu',
                id: 'orientation',
                label: 'Orientation',
                icon: 'orientation',
                size: 'large',
                keytip: 'O',
                items: [
                  {
                    id: 'portrait',
                    label: 'Portrait',
                    checked: !landscape,
                    onSelect: () => exec(setOrientation('portrait')),
                  },
                  {
                    id: 'landscape',
                    label: 'Landscape',
                    checked: landscape,
                    onSelect: () => exec(setOrientation('landscape')),
                  },
                ],
              },
              {
                type: 'menu',
                id: 'size',
                label: 'Size',
                icon: 'pageSize',
                size: 'large',
                keytip: 'SZ',
                items: [
                  {
                    id: 'letter',
                    label: 'Letter (8.5" × 11")',
                    checked: Math.abs(short - LETTER.width) < 1,
                    onSelect: () => exec(setPaperSize(LETTER)),
                  },
                  {
                    id: 'a4',
                    label: 'A4 (21 cm × 29.7 cm)',
                    checked: Math.abs(short - A4.width) < 1,
                    onSelect: () => exec(setPaperSize(A4)),
                  },
                ],
              },
              { type: 'separator', id: 'ps-sep' },
              {
                type: 'button',
                id: 'breaks',
                command: 'insert.pageBreak',
                icon: 'breaks',
                keytip: 'B',
              },
            ],
          },
        ],
      },
      {
        id: 'references',
        label: 'References',
        keytip: 'S',
        groups: [
          {
            id: 'toc',
            label: 'Table of Contents',
            controls: [
              {
                type: 'button',
                id: 'toc-insert',
                command: 'references.toc',
                icon: 'styles',
                size: 'large',
                keytip: 'T',
              },
              {
                type: 'button',
                id: 'toc-update',
                command: 'references.updateToc',
                icon: 'readMode',
                size: 'small',
                keytip: 'U',
              },
            ],
          },
          {
            id: 'footnotes',
            label: 'Footnotes',
            controls: [
              {
                type: 'button',
                id: 'footnote-insert',
                command: 'references.footnote',
                label: 'Insert Footnote',
                icon: 'pageNumber',
                size: 'large',
                keytip: 'F',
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
                type: 'toggle',
                id: 'spell',
                command: 'review.spelling',
                label: 'Spelling',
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
            id: 'assistant',
            label: 'Assistant',
            icon: 'spelling',
            controls: [
              {
                type: 'toggle',
                id: 'assistant',
                command: 'review.assistant',
                icon: 'readMode',
                size: 'large',
                keytip: 'I',
              },
            ],
          },
          {
            id: 'tracking',
            label: 'Tracking',
            icon: 'trackChanges',
            controls: [
              {
                type: 'toggle',
                id: 'track-toggle',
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
                type: 'split',
                id: 'change-accept',
                command: 'review.accept',
                icon: 'accept',
                size: 'large',
                keytip: 'A',
                items: [
                  { id: 'accept-one', command: 'review.accept' },
                  { id: 'accept-all', command: 'review.acceptAll' },
                ],
              },
              {
                type: 'split',
                id: 'change-reject',
                command: 'review.reject',
                icon: 'reject',
                keytip: 'J',
                items: [
                  { id: 'reject-one', command: 'review.reject' },
                  { id: 'reject-all', command: 'review.rejectAll' },
                ],
              },
              {
                type: 'button',
                id: 'change-prev',
                command: 'review.previousChange',
                label: 'Previous',
                icon: 'chevronLeft',
                keytip: 'F',
              },
              {
                type: 'button',
                id: 'change-next',
                command: 'review.nextChange',
                label: 'Next',
                icon: 'chevronRight',
                keytip: 'H',
              },
            ],
          },
          {
            id: 'comments',
            label: 'Comments',
            icon: 'comment',
            controls: [
              {
                type: 'button',
                id: 'comment-new',
                command: 'review.newComment',
                label: 'New Comment',
                icon: 'comment',
                size: 'large',
                keytip: 'C',
              },
              {
                type: 'menu',
                id: 'comment-delete',
                label: 'Delete',
                icon: 'close',
                keytip: 'D',
                items: [
                  { id: 'comment-delete-one', command: 'review.deleteComment', label: 'Delete' },
                  {
                    id: 'comment-delete-all',
                    command: 'review.deleteAllComments',
                    label: 'Delete All Comments in Document',
                  },
                ],
              },
              {
                type: 'button',
                id: 'comment-prev',
                command: 'review.previousComment',
                label: 'Previous',
                icon: 'chevronLeft',
                keytip: 'V',
              },
              {
                type: 'button',
                id: 'comment-next',
                command: 'review.nextComment',
                label: 'Next',
                icon: 'chevronRight',
                keytip: 'N',
              },
              {
                type: 'toggle',
                id: 'comment-show',
                command: 'review.showComments',
                label: 'Show Comments',
                icon: 'comment',
                keytip: 'P',
              },
            ],
          },
        ],
      },
      {
        id: 'mailings',
        label: 'Mailings',
        keytip: 'M',
        groups: [
          {
            id: 'start',
            label: 'Start Mail Merge',
            controls: [
              {
                type: 'button',
                id: 'merge-recipients',
                command: 'mailings.recipients',
                icon: 'table',
                size: 'large',
                keytip: 'R',
              },
            ],
          },
          {
            id: 'fields',
            label: 'Write & Insert Fields',
            controls: [
              {
                type: 'menu',
                id: 'merge-field',
                label: 'Insert Merge Field',
                icon: 'insert',
                size: 'large',
                keytip: 'I',
                items: (ctx.mergeData?.fields ?? []).length
                  ? ctx.mergeData!.fields.map((field) => ({
                      id: `merge-field-${field}`,
                      label: field,
                      onSelect: () => exec(insertMergeField(field)),
                    }))
                  : [
                      {
                        id: 'merge-field-none',
                        label: 'Select recipients first',
                        disabled: true,
                        onSelect: () => {},
                      },
                    ],
              },
            ],
          },
          {
            id: 'preview',
            label: 'Preview Results',
            controls: [
              {
                type: 'toggle',
                id: 'merge-preview',
                command: 'mailings.preview',
                icon: 'readMode',
                size: 'large',
                keytip: 'P',
              },
              {
                type: 'button',
                id: 'merge-prev',
                command: 'mailings.previousRecord',
                label: 'Previous',
                icon: 'chevronLeft',
              },
              {
                type: 'button',
                id: 'merge-next',
                command: 'mailings.nextRecord',
                label:
                  ctx.previewRecord === null
                    ? 'Next'
                    : `Next (${ctx.previewRecord + 1} of ${ctx.mergeData?.records.length ?? 0})`,
                icon: 'chevronRight',
              },
            ],
          },
          {
            id: 'finish',
            label: 'Finish',
            controls: [
              {
                type: 'button',
                id: 'merge-finish',
                command: 'mailings.finish',
                icon: 'save',
                size: 'large',
                keytip: 'F',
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
            id: 'zoom',
            label: 'Zoom',
            icon: 'zoom',
            controls: [
              {
                type: 'menu',
                id: 'zoom-menu',
                label: 'Zoom',
                icon: 'zoom',
                size: 'large',
                keytip: 'Q',
                items: ZOOM_PRESETS.map((z) => ({
                  id: `zoom-${z}`,
                  label: `${z}%`,
                  checked: ctx.zoom === z,
                  onSelect: () => ctx.setZoom(z),
                })),
              },
              {
                type: 'button',
                id: 'zoom-100',
                command: 'view.zoom100',
                icon: 'zoom',
                size: 'large',
                keytip: 'J',
              },
              { type: 'button', id: 'zoom-in', command: 'view.zoomIn', icon: 'plus' },
              { type: 'button', id: 'zoom-out', command: 'view.zoomOut', icon: 'minus' },
            ],
          },
        ],
      },
      {
        id: 'table-layout',
        label: 'Table Layout',
        keytip: 'JL',
        visible: values.inTable,
        contextual: { id: 'table', label: 'Table', color: 'var(--wd-ctx-table)' },
        groups: [
          {
            id: 'rows-cols',
            label: 'Rows & Columns',
            controls: [
              { type: 'button', id: 't-above', command: 'table.insertAbove', icon: 'plus' },
              { type: 'button', id: 't-below', command: 'table.insertBelow', icon: 'plus' },
              { type: 'button', id: 't-left', command: 'table.insertLeft', icon: 'plus' },
              { type: 'button', id: 't-right', command: 'table.insertRight', icon: 'plus' },
            ],
          },
          {
            id: 'delete',
            label: 'Delete',
            controls: [
              { type: 'button', id: 't-del-row', command: 'table.deleteRow', icon: 'minus' },
              { type: 'button', id: 't-del-col', command: 'table.deleteColumn', icon: 'minus' },
              { type: 'button', id: 't-delete', command: 'table.delete', icon: 'reject' },
            ],
          },
          {
            id: 'merge',
            label: 'Merge',
            controls: [
              { type: 'button', id: 't-merge', command: 'table.merge', icon: 'table' },
              { type: 'button', id: 't-split', command: 'table.split', icon: 'columns' },
            ],
          },
        ],
      },
    ],
  };
}
