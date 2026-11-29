import type { GalleryItem, MenuItemDef, RibbonDefinition, RibbonGroup } from '@workdeck/ui';
import { LAYOUTS, layoutPlaceholders } from '../model/layouts';
import { setFill, setOutline } from '../model/ops';
import { resolveColor, THEMES, tint } from '../model/themes';
import type {
  AutoShape,
  ColorValue,
  Direction,
  Fill,
  GradientFill,
  LayoutId,
  Presentation,
  Theme,
} from '../model/types';
import {
  currentRun,
  EFFECTS,
  FONT_SIZES,
  formatRuns,
  GEOMETRIES,
  insertTable,
  selectedAnimation,
  TRANSITIONS,
} from './commands';
import type { SlidesController } from './controller';
import { geometryIcon, slidesIcon } from './icons';

const FONTS = [
  'Arial',
  'Calibri',
  'Cambria',
  'Courier New',
  'Georgia',
  'Palatino Linotype',
  'Segoe UI',
  'Segoe UI Semibold',
  'Tahoma',
  'Times New Roman',
  'Trebuchet MS',
  'Verdana',
];

const OUTLINE_WEIGHTS = [0.75, 1, 1.5, 2.25, 3, 4.5, 6];

function layoutPreview(layout: LayoutId, deck: Presentation) {
  const { width: W, height: H } = deck.size;
  return (
    <svg viewBox={`0 0 ${W} ${H}`} width={64} height={(64 * H) / W} aria-hidden="true">
      <rect width={W} height={H} fill="#fff" stroke="#999" strokeWidth={8} />
      {layoutPlaceholders(layout, deck.size).map((p, i) => (
        <rect
          key={i}
          x={p.x}
          y={p.y}
          width={p.w}
          height={p.h}
          fill={p.role.includes('itle') ? '#c9d4e3' : '#eceff3'}
          stroke="#8896a8"
          strokeWidth={6}
          strokeDasharray="20 14"
        />
      ))}
    </svg>
  );
}

function layoutItems(command: (id: LayoutId) => string, deck: Presentation): MenuItemDef[] {
  return LAYOUTS.map((l) => ({
    id: l.id,
    command: command(l.id),
    label: l.name,
    icon: layoutPreview(l.id, deck),
  }));
}

function themePreview(theme: Theme) {
  const c = theme.colors;
  return (
    <span className="wd-sl-theme-tile" style={{ background: c.lt1, color: c.dk1 }}>
      <span style={{ fontFamily: `'${theme.majorFont}'`, fontSize: 18 }}>Aa</span>
      <span className="wd-sl-theme-swatches">
        {(['accent1', 'accent2', 'accent3', 'accent4'] as const).map((k) => (
          <span key={k} style={{ background: c[k] }} />
        ))}
      </span>
      <span className="wd-sl-theme-name">{theme.name}</span>
    </span>
  );
}

const QUICK_STYLES: {
  id: string;
  label: string;
  fill: string | null;
  line: string | null;
  width: number;
}[] = [
  ...(['accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6'] as const).map((a, i) => ({
    id: `filled-${a}`,
    label: `Colored Fill - Accent ${i + 1}`,
    fill: a,
    line: 'dk2',
    width: 1,
  })),
  { id: 'subtle', label: 'Subtle Fill', fill: 'lt2', line: 'accent1', width: 1 },
  { id: 'outline', label: 'Outline Only', fill: null, line: 'accent1', width: 2.25 },
];

/** The colour a fill is based on: its colour, or a gradient's last stop. */
function baseColor(fill: Fill | undefined): ColorValue {
  if (fill?.type === 'solid') return fill.color;
  if (fill?.type === 'gradient') return fill.stops.at(-1)?.color ?? 'accent1';
  return 'accent1';
}

const GRADIENTS = [
  { id: 'down', label: 'Linear Down', angle: 90 },
  { id: 'right', label: 'Linear Right', angle: 0 },
  { id: 'diagonal', label: 'Linear Diagonal', angle: 45 },
  { id: 'radial', label: 'From Center', angle: 0, radial: true },
] as const;

/** Gradient presets running from a light tint of `base` to `base`, plus one to remove it. */
function gradientItems(
  theme: Theme,
  base: ColorValue | undefined,
  disabled: boolean,
  apply: (g: GradientFill | undefined) => void,
): MenuItemDef[] {
  const color = base ?? 'accent1';
  return [
    ...GRADIENTS.map((p) => ({
      id: `gradient-${p.id}`,
      label: p.label,
      disabled,
      onSelect: () => {
        const g: GradientFill = {
          type: 'gradient',
          angle: p.angle,
          stops: [
            { position: 0, color: tint(resolveColor(theme, color), 0.35) },
            { position: 1, color },
          ],
        };
        if ('radial' in p) g.radial = true;
        apply(g);
      },
    })),
    { id: 'gradient-none', label: 'No Gradient', disabled, onSelect: () => apply(undefined) },
  ];
}

export function slidesRibbon(ctl: SlidesController, deck: Presentation): RibbonDefinition {
  const run = currentRun(ctl);
  const slide = ctl.store.currentSlide;
  const shapes = ctl.selectedShapes;
  const auto = shapes.find((s): s is AutoShape => s.type === 'shape');
  const setBackground = (background: ColorValue | GradientFill | undefined) => {
    const ids = ctl.targetSlideIds;
    ctl.store.apply('Background', (d) => {
      for (const s of d.slides) {
        if (!ids.includes(s.id)) continue;
        if (background) s.background = background;
        else delete s.background;
      }
    });
  };
  const theme = deck.theme;
  const transition = slide?.transition;
  const anim = selectedAnimation(ctl);

  const applyShapes = (label: string, fn: (s: (typeof shapes)[number]) => void) => {
    const ids = ctl.store.selection.shapeIds;
    ctl.store.applySlide(label, (sl) => {
      for (const s of sl.shapes) if (ids.includes(s.id)) fn(s);
    });
  };

  const updateAnimation = (patch: Record<string, unknown>) => {
    if (!anim) return;
    ctl.store.applySlide('Animation Timing', (sl) => {
      const a = sl.animations.find((x) => x.id === anim.id);
      if (a) Object.assign(a, patch);
    });
  };

  const updateTransition = (patch: Record<string, unknown>) => {
    const ids = ctl.targetSlideIds;
    ctl.store.apply('Transition Timing', (d) => {
      for (const s of d.slides)
        if (ids.includes(s.id) && s.transition) Object.assign(s.transition, patch);
    });
  };

  const shapeGallery: GalleryItem[] = GEOMETRIES.map((g) => ({
    id: g.id,
    label: g.label,
    preview: geometryIcon(g.id === 'arrow' ? 'line' : g.id, 28, g.id === 'arrow'),
    command: `insert.shape.${g.id}`,
  }));

  const clipboard: RibbonGroup = {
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
      {
        type: 'button',
        id: 'dup',
        command: 'edit.duplicate',
        icon: slidesIcon('duplicate', 16),
        keytip: 'D',
      },
    ],
  };

  const slidesGroup: RibbonGroup = {
    id: 'slides',
    label: 'Slides',
    icon: slidesIcon('newSlide', 16),
    priority: 3,
    controls: [
      {
        type: 'split',
        id: 'new-slide',
        command: 'slide.new',
        icon: slidesIcon('newSlide', 32),
        size: 'large',
        keytip: 'I',
        items: [
          { type: 'header', label: 'New slide layout' },
          ...layoutItems((id) => `slide.new.${id}`, deck),
          { type: 'separator' },
          { id: 'dup-slide', command: 'slide.duplicate' },
        ],
      },
      {
        type: 'menu',
        id: 'layout',
        label: 'Layout',
        icon: slidesIcon('layout', 16),
        keytip: 'L',
        items: layoutItems((id) => `slide.layout.${id}`, deck),
      },
      {
        type: 'button',
        id: 'reset',
        command: 'slide.reset',
        icon: slidesIcon('reset', 16),
        keytip: 'A',
      },
      {
        type: 'button',
        id: 'del-slide',
        command: 'slide.delete',
        icon: slidesIcon('deleteSlide', 16),
      },
    ],
  };

  const font: RibbonGroup = {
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
            value: run?.font ?? `${theme.minorFont}`,
            options: [...new Set([theme.majorFont, theme.minorFont, ...FONTS])],
            width: 130,
            editable: true,
            onChange: (f) => formatRuns(ctl, 'Font', { font: f }),
            renderOption: (f) => <span style={{ fontFamily: `'${f}'` }}>{f}</span>,
          },
          {
            type: 'combo',
            id: 'font-size',
            label: 'Font Size',
            keytip: 'FS',
            value: run?.size !== undefined ? String(run.size) : '',
            options: FONT_SIZES.map(String),
            width: 52,
            editable: true,
            onChange: (v) => {
              const size = parseFloat(v);
              if (size >= 1 && size <= 4000) formatRuns(ctl, 'Font Size', { size });
            },
          },
          { type: 'button', id: 'grow', command: 'format.grow', icon: 'growFont', keytip: 'FG' },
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
          { type: 'toggle', id: 'bold', command: 'format.bold', icon: 'bold', keytip: '1' },
          { type: 'toggle', id: 'italic', command: 'format.italic', icon: 'italic', keytip: '2' },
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
            type: 'color',
            id: 'font-color',
            label: 'Font Color',
            icon: 'fontColor',
            keytip: 'FC',
            value: run?.color ? resolveColor(theme, run.color) : null,
            onChange: (color) => formatRuns(ctl, 'Font Color', { color: color ?? undefined }),
          },
        ],
      },
    ],
  };

  const paragraph: RibbonGroup = {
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
          { type: 'button', id: 'indent', command: 'format.indent', icon: 'indent', keytip: 'AI' },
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
            id: 'valign',
            label: 'Align Text',
            icon: 'lineSpacing',
            size: 'small',
            items: (['top', 'middle', 'bottom'] as const).map((anchor) => ({
              id: `anchor-${anchor}`,
              label: anchor[0]!.toUpperCase() + anchor.slice(1),
              checked: auto?.text?.anchor === anchor,
              onSelect: () =>
                applyShapes('Align Text', (s) => {
                  if (s.type === 'shape' && s.text) s.text.anchor = anchor;
                }),
            })),
          },
        ],
      },
    ],
  };

  const arrangeItems: MenuItemDef[] = [
    { type: 'header', label: 'Order Objects' },
    { id: 'front', command: 'arrange.front', icon: slidesIcon('forward', 16) },
    { id: 'back', command: 'arrange.back', icon: slidesIcon('backward', 16) },
    { id: 'forward', command: 'arrange.forward' },
    { id: 'backward', command: 'arrange.backward' },
    { type: 'header', label: 'Group Objects' },
    { id: 'group', command: 'arrange.group', icon: slidesIcon('group', 16) },
    { id: 'ungroup', command: 'arrange.ungroup', icon: slidesIcon('ungroup', 16) },
    { type: 'header', label: 'Position Objects' },
    {
      id: 'align',
      label: 'Align',
      icon: slidesIcon('align', 16),
      items: [
        { id: 'al', command: 'arrange.align.left' },
        { id: 'ac', command: 'arrange.align.center' },
        { id: 'ar', command: 'arrange.align.right' },
        { type: 'separator' },
        { id: 'at', command: 'arrange.align.top' },
        { id: 'am', command: 'arrange.align.middle' },
        { id: 'ab', command: 'arrange.align.bottom' },
        { type: 'separator' },
        { id: 'dh', command: 'arrange.distribute.h' },
        { id: 'dv', command: 'arrange.distribute.v' },
      ],
    },
  ];

  const drawing: RibbonGroup = {
    id: 'drawing',
    label: 'Drawing',
    icon: 'shapes',
    priority: 1,
    controls: [
      {
        type: 'gallery',
        id: 'shapes',
        label: 'Shapes',
        items: shapeGallery,
        columns: 3,
        itemWidth: 34,
        keytip: 'SH',
      },
      {
        type: 'menu',
        id: 'arrange',
        label: 'Arrange',
        icon: slidesIcon('arrange', 32),
        size: 'large',
        items: arrangeItems,
        keytip: 'G',
      },
      {
        type: 'menu',
        id: 'quick-styles',
        label: 'Quick Styles',
        icon: slidesIcon('quickStyles', 32),
        size: 'large',
        keytip: 'Q',
        items: QUICK_STYLES.map((q) => ({
          id: q.id,
          label: q.label,
          disabled: !ctl.hasSelection,
          icon: (
            <span
              className="wd-sl-quick-style"
              style={{
                background: q.fill ? resolveColor(theme, q.fill) : 'transparent',
                borderColor: q.line ? resolveColor(theme, q.line) : 'transparent',
                borderWidth: q.width > 1.5 ? 2 : 1,
              }}
            />
          ),
          onSelect: () =>
            applyShapes('Quick Style', (s) => {
              setFill(s, q.fill ? { type: 'solid', color: q.fill } : { type: 'none' });
              setOutline(s, { color: q.line, width: q.width });
            }),
        })),
      },
      {
        type: 'row',
        id: 'fill-row',
        controls: [
          {
            type: 'color',
            id: 'shape-fill',
            label: 'Shape Fill',
            icon: slidesIcon('fill', 16),
            keytip: 'SF',
            automaticLabel: 'No Fill',
            value: auto?.fill.type === 'solid' ? resolveColor(theme, auto.fill.color) : null,
            onChange: (color) =>
              applyShapes('Shape Fill', (s) =>
                setFill(s, color ? { type: 'solid', color } : { type: 'none' }),
              ),
          },
          {
            type: 'menu',
            id: 'shape-gradient',
            label: 'Gradient',
            icon: slidesIcon('fill', 16),
            size: 'small',
            items: gradientItems(theme, auto && baseColor(auto.fill), !ctl.hasSelection, (g) =>
              applyShapes('Gradient', (s) =>
                setFill(s, g ?? { type: 'solid', color: baseColor(auto?.fill) }),
              ),
            ),
          },
        ],
      },
      {
        type: 'row',
        id: 'outline-row',
        controls: [
          {
            type: 'color',
            id: 'shape-outline',
            label: 'Shape Outline',
            icon: slidesIcon('outline', 16),
            keytip: 'SO',
            automaticLabel: 'No Outline',
            value: auto?.outline.color ? resolveColor(theme, auto.outline.color) : null,
            onChange: (color) => applyShapes('Shape Outline', (s) => setOutline(s, { color })),
          },
          {
            type: 'menu',
            id: 'outline-weight',
            label: 'Weight',
            size: 'small',
            icon: 'lineSpacing',
            items: OUTLINE_WEIGHTS.map((w) => ({
              id: `w-${w}`,
              label: `${w} pt`,
              checked: auto?.outline.width === w,
              onSelect: () => applyShapes('Outline Weight', (s) => setOutline(s, { width: w })),
            })),
          },
        ],
      },
    ],
  };

  const directionItems = (): MenuItemDef[] => {
    if (!transition || transition.type === 'none' || transition.type === 'fade') {
      return [{ id: 'none', label: 'No options', disabled: true }];
    }
    const dirs: [string, string][] =
      transition.type === 'split'
        ? [
            ['vert-out', 'Vertical Out'],
            ['vert-in', 'Vertical In'],
            ['horz-out', 'Horizontal Out'],
            ['horz-in', 'Horizontal In'],
          ]
        : [
            ['u', 'From Bottom'],
            ['d', 'From Top'],
            ['l', 'From Right'],
            ['r', 'From Left'],
          ];
    return dirs.map(([value, label]) => ({
      id: value,
      label,
      checked: transition.direction === value,
      onSelect: () => updateTransition({ direction: value }),
    }));
  };

  const durationOptions = ['0.25', '0.5', '0.75', '1.00', '1.50', '2.00', '3.00'];

  return {
    fileTab: { onOpen: () => ctl.setUi({ backstage: true, backstagePage: 'info' }) },
    tabs: [
      {
        id: 'home',
        label: 'Home',
        keytip: 'H',
        groups: [
          clipboard,
          slidesGroup,
          font,
          paragraph,
          drawing,
          {
            id: 'editing',
            label: 'Editing',
            icon: 'select',
            priority: 0,
            controls: [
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
            id: 'ins-slides',
            label: 'Slides',
            controls: [
              {
                type: 'split',
                id: 'ins-new-slide',
                command: 'slide.new',
                icon: slidesIcon('newSlide', 32),
                size: 'large',
                keytip: 'I',
                items: layoutItems((id) => `slide.new.${id}`, deck),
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
                  ...[
                    [2, 2],
                    [3, 3],
                    [4, 3],
                    [5, 4],
                  ].map(([rows, cols]) => ({
                    id: `t-${rows}x${cols}`,
                    label: `${cols} × ${rows} Table`,
                    disabled: !slide,
                    onSelect: () => insertTable(ctl, rows!, cols!),
                  })),
                  { type: 'separator' as const },
                  { id: 'table-dialog', command: 'insert.table' },
                ],
              },
            ],
          },
          {
            id: 'images',
            label: 'Images',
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
            id: 'illustrations',
            label: 'Illustrations',
            controls: [
              {
                type: 'menu',
                id: 'ins-shapes',
                label: 'Shapes',
                icon: 'shapes',
                size: 'large',
                keytip: 'SH',
                items: GEOMETRIES.map((g) => ({
                  id: g.id,
                  command: `insert.shape.${g.id}`,
                  label: g.label,
                  icon: geometryIcon(g.id === 'arrow' ? 'line' : g.id, 16, g.id === 'arrow'),
                })),
              },
            ],
          },
          {
            id: 'text',
            label: 'Text',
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
        ],
      },
      {
        id: 'design',
        label: 'Design',
        keytip: 'G',
        groups: [
          {
            id: 'themes',
            label: 'Themes',
            icon: slidesIcon('theme', 16),
            controls: [
              {
                type: 'gallery',
                id: 'theme-gallery',
                label: 'Themes',
                items: THEMES.map((t) => ({
                  id: t.id,
                  label: t.name,
                  preview: themePreview(t),
                  command: `design.theme.${t.id}`,
                })),
                selected: deck.theme.id,
                itemWidth: 84,
                columns: 6,
              },
            ],
          },
          {
            id: 'customize',
            label: 'Customize',
            controls: [
              {
                type: 'menu',
                id: 'slide-size',
                label: 'Slide Size',
                icon: slidesIcon('slideSize', 32),
                size: 'large',
                keytip: 'S',
                items: [
                  { id: 'wide', command: 'design.size.16x9' },
                  { id: 'std', command: 'design.size.4x3' },
                ],
              },
              {
                type: 'color',
                id: 'background',
                label: 'Format Background',
                icon: slidesIcon('background', 16),
                keytip: 'B',
                automaticLabel: 'Theme Background',
                value:
                  typeof slide?.background === 'string'
                    ? resolveColor(theme, slide.background)
                    : null,
                onChange: (color) => setBackground(color ?? undefined),
              },
              {
                type: 'menu',
                id: 'background-gradient',
                label: 'Background Gradient',
                icon: slidesIcon('background', 16),
                size: 'small',
                items: gradientItems(
                  theme,
                  typeof slide?.background === 'string' ? slide.background : undefined,
                  !slide,
                  setBackground,
                ),
              },
            ],
          },
        ],
      },
      {
        id: 'transitions',
        label: 'Transitions',
        keytip: 'K',
        groups: [
          {
            id: 'transition-gallery',
            label: 'Transition to This Slide',
            icon: slidesIcon('transition', 16),
            controls: [
              {
                type: 'gallery',
                id: 'transitions',
                label: 'Transitions',
                items: TRANSITIONS.map((t) => ({
                  id: t.id,
                  label: t.label,
                  preview: (
                    <span className="wd-sl-gallery-tile">
                      {slidesIcon(t.id === 'none' ? 'remove' : 'transition', 24)}
                      <span>{t.label}</span>
                    </span>
                  ),
                  command: `transition.${t.id}`,
                })),
                selected: transition?.type ?? 'none',
                itemWidth: 60,
                columns: 5,
              },
              {
                type: 'menu',
                id: 'effect-options',
                label: 'Effect Options',
                icon: slidesIcon('effectOptions', 32),
                size: 'large',
                items: directionItems(),
              },
            ],
          },
          {
            id: 'timing',
            label: 'Timing',
            controls: [
              {
                type: 'combo',
                id: 'transition-duration',
                label: 'Duration',
                value: transition ? (transition.duration / 1000).toFixed(2) : '',
                options: durationOptions,
                width: 60,
                editable: true,
                onChange: (v) => {
                  const s = parseFloat(v);
                  if (s > 0 && s <= 60) updateTransition({ duration: Math.round(s * 1000) });
                },
              },
              {
                type: 'button',
                id: 'apply-all',
                command: 'transition.applyAll',
                icon: slidesIcon('applyAll', 16),
              },
            ],
          },
        ],
      },
      {
        id: 'animations',
        label: 'Animations',
        keytip: 'A',
        groups: [
          {
            id: 'animation-gallery',
            label: 'Animation',
            icon: slidesIcon('animation', 16),
            controls: [
              {
                type: 'gallery',
                id: 'animations',
                label: 'Animations',
                items: [
                  {
                    id: 'none',
                    label: 'None',
                    command: 'animation.none',
                    preview: (
                      <span className="wd-sl-gallery-tile">
                        {slidesIcon('remove', 22)}
                        <span>None</span>
                      </span>
                    ),
                  },
                  ...(['entrance', 'exit'] as const).flatMap((kind) =>
                    EFFECTS.map((e) => ({
                      id: `${kind}-${e.effect}`,
                      label: kind === 'entrance' ? e.entrance : e.exit,
                      command: `animation.${kind}.${e.effect}`,
                      preview: (
                        <span className={`wd-sl-gallery-tile wd-sl-gallery-tile--${kind}`}>
                          {slidesIcon('animation', 22)}
                          <span>{kind === 'entrance' ? e.entrance : e.exit}</span>
                        </span>
                      ),
                    })),
                  ),
                ],
                selected: anim ? `${anim.kind}-${anim.effect}` : 'none',
                itemWidth: 64,
                columns: 5,
              },
              {
                type: 'menu',
                id: 'anim-direction',
                label: 'Effect Options',
                icon: slidesIcon('effectOptions', 32),
                size: 'large',
                items:
                  anim?.effect === 'fly'
                    ? (
                        [
                          ['d', 'From Bottom'],
                          ['u', 'From Top'],
                          ['l', 'From Left'],
                          ['r', 'From Right'],
                        ] as [Direction, string][]
                      ).map(([d, label]) => ({
                        id: d,
                        label,
                        checked: anim.direction === d,
                        onSelect: () => updateAnimation({ direction: d }),
                      }))
                    : [{ id: 'none', label: 'No options', disabled: true }],
              },
            ],
          },
          {
            id: 'anim-timing',
            label: 'Timing',
            controls: [
              {
                type: 'combo',
                id: 'anim-start',
                label: 'Start',
                value: anim
                  ? {
                      onClick: 'On Click',
                      withPrevious: 'With Previous',
                      afterPrevious: 'After Previous',
                    }[anim.trigger]
                  : '',
                options: ['On Click', 'With Previous', 'After Previous'],
                width: 110,
                command: 'animation.earlier',
                onChange: (v) =>
                  updateAnimation({
                    trigger:
                      v === 'With Previous'
                        ? 'withPrevious'
                        : v === 'After Previous'
                          ? 'afterPrevious'
                          : 'onClick',
                  }),
              },
              {
                type: 'combo',
                id: 'anim-duration',
                label: 'Duration',
                value: anim ? (anim.duration / 1000).toFixed(2) : '',
                options: durationOptions,
                width: 60,
                editable: true,
                onChange: (v) => {
                  const s = parseFloat(v);
                  if (s > 0 && s <= 60) updateAnimation({ duration: Math.round(s * 1000) });
                },
              },
              {
                type: 'button',
                id: 'earlier',
                command: 'animation.earlier',
                icon: slidesIcon('earlier', 16),
              },
              {
                type: 'button',
                id: 'later',
                command: 'animation.later',
                icon: slidesIcon('later', 16),
              },
            ],
          },
        ],
      },
      {
        id: 'show',
        label: 'Slide Show',
        keytip: 'S',
        groups: [
          {
            id: 'start-show',
            label: 'Start Slide Show',
            controls: [
              {
                type: 'button',
                id: 'from-start',
                command: 'show.fromBeginning',
                icon: slidesIcon('play', 32),
                size: 'large',
                keytip: 'B',
              },
              {
                type: 'button',
                id: 'from-current',
                command: 'show.fromCurrent',
                icon: slidesIcon('playCurrent', 32),
                size: 'large',
                keytip: 'C',
              },
              {
                type: 'button',
                id: 'presenter',
                command: 'show.presenter',
                icon: slidesIcon('presenter', 32),
                size: 'large',
                keytip: 'V',
              },
            ],
          },
          {
            id: 'setup',
            label: 'Set Up',
            controls: [
              {
                type: 'toggle',
                id: 'hide-slide',
                command: 'slide.hide',
                icon: slidesIcon('hide', 32),
                size: 'large',
                keytip: 'H',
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
            label: 'Presentation Views',
            controls: [
              {
                type: 'toggle',
                id: 'v-normal',
                command: 'view.normal',
                icon: slidesIcon('normal', 32),
                size: 'large',
                keytip: 'N',
              },
              {
                type: 'toggle',
                id: 'v-sorter',
                command: 'view.sorter',
                icon: slidesIcon('sorter', 32),
                size: 'large',
                keytip: 'I',
              },
              {
                type: 'toggle',
                id: 'v-notes',
                command: 'view.notes',
                icon: slidesIcon('notesPage', 32),
                size: 'large',
                keytip: 'T',
              },
            ],
          },
          {
            id: 'zoom',
            label: 'Zoom',
            controls: [
              {
                type: 'button',
                id: 'zoom-in',
                command: 'view.zoomIn',
                icon: 'zoom',
                size: 'large',
                keytip: 'Q',
              },
              { type: 'button', id: 'zoom-out', command: 'view.zoomOut', icon: 'minus' },
              {
                type: 'toggle',
                id: 'fit',
                command: 'view.fit',
                icon: slidesIcon('fit', 16),
                keytip: 'F',
              },
            ],
          },
        ],
      },
    ],
  };
}
