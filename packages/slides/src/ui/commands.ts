import { CommandRegistry, type Command } from '@workdeck/core';
import { LAYOUTS } from '../model/layouts';
import {
  addSlide,
  alignShapes,
  applyParagraphFormat,
  applyRunFormat,
  changeIndent,
  createArrow,
  createAutoShape,
  createTable,
  createTextBox,
  deleteShapes,
  deleteSlides,
  distributeShapes,
  duplicateSlides,
  groupShapes,
  reorderShapes,
  resetSlide,
  setLayout,
  setShapeAnimation,
  setSlideSize,
  dropDesign,
  slideIndex,
  textBodies,
  ungroupShapes,
  type AlignMode,
  type RunFormat,
  type ZOrder,
} from '../model/ops';
import { THEMES } from '../model/themes';
import type {
  AnimationEffect,
  Geometry,
  LayoutId,
  Paragraph,
  Shape,
  TextRun,
  TransitionType,
} from '../model/types';
import { SLIDE_16_9, SLIDE_4_3 } from '../model/types';
import type { SlidesController } from './controller';

type Ctl = SlidesController;

export const FONT_SIZES = [
  8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 40, 44, 48, 54, 60, 66, 72, 80, 88, 96,
];

export const GEOMETRIES: { id: Geometry | 'arrow'; label: string }[] = [
  { id: 'line', label: 'Line' },
  { id: 'arrow', label: 'Arrow' },
  { id: 'rect', label: 'Rectangle' },
  { id: 'roundRect', label: 'Rounded Rectangle' },
  { id: 'ellipse', label: 'Oval' },
  { id: 'triangle', label: 'Triangle' },
  { id: 'rightArrow', label: 'Block Arrow' },
  { id: 'star5', label: 'Star' },
  { id: 'wedgeRectCallout', label: 'Callout' },
];

export const TRANSITIONS: { id: TransitionType; label: string }[] = [
  { id: 'none', label: 'None' },
  { id: 'fade', label: 'Fade' },
  { id: 'push', label: 'Push' },
  { id: 'wipe', label: 'Wipe' },
  { id: 'split', label: 'Split' },
];

export const EFFECTS: { effect: AnimationEffect; entrance: string; exit: string }[] = [
  { effect: 'appear', entrance: 'Appear', exit: 'Disappear' },
  { effect: 'fade', entrance: 'Fade', exit: 'Fade Out' },
  { effect: 'fly', entrance: 'Fly In', exit: 'Fly Out' },
  { effect: 'zoom', entrance: 'Zoom', exit: 'Zoom Out' },
];

/** The first run of the selection, for ribbon state. */
export function currentRun(ctl: Ctl): TextRun | undefined {
  for (const s of ctl.selectedShapes) {
    for (const body of textBodies(s)) {
      for (const p of body.paragraphs) if (p.runs[0]) return p.runs[0];
    }
  }
  return undefined;
}

export function currentParagraph(ctl: Ctl): Paragraph | undefined {
  for (const s of ctl.selectedShapes) {
    for (const body of textBodies(s)) if (body.paragraphs[0]) return body.paragraphs[0];
  }
  return undefined;
}

const hasShapes = (ctl: Ctl) => ctl.hasSelection;
const hasSlide = (ctl: Ctl) => !!ctl.store.currentSlide;
const textCapable = (s: Shape) => s.type === 'shape' || s.type === 'table' || s.type === 'group';

/** Applies run formatting to the text being edited, or to every selected shape. */
export function formatRuns(ctl: Ctl, label: string, format: RunFormat): void {
  const editor = ctl.textEditor;
  if (editor) {
    if (format.size !== undefined) editor.setFontSize(format.size);
    if (format.font !== undefined) editor.setFontName(format.font);
    if ('color' in format) editor.setColor(format.color ?? null);
    return;
  }
  const ids = ctl.store.selection.shapeIds;
  ctl.store.applySlide(label, (slide) => {
    for (const s of slide.shapes) if (ids.includes(s.id)) applyRunFormat(s, format);
  });
}

function toggle(
  id: string,
  label: string,
  key: 'bold' | 'italic' | 'underline' | 'strike',
  shortcut?: string,
): Command<Ctl> {
  const exec = {
    bold: 'bold',
    italic: 'italic',
    underline: 'underline',
    strike: 'strikeThrough',
  } as const;
  return {
    id,
    label,
    shortcut,
    isEnabled: (ctl) => !!ctl.textEditor || ctl.selectedShapes.some(textCapable),
    isChecked: (ctl) => !!currentRun(ctl)?.[key],
    run: (ctl) => {
      if (ctl.textEditor) return ctl.textEditor.inline(exec[key]);
      formatRuns(ctl, label, { [key]: !currentRun(ctl)?.[key] });
    },
  };
}

function paragraphFormat(ctl: Ctl, label: string, patch: Partial<Paragraph>) {
  if (ctl.textEditor) {
    ctl.textEditor.paragraph({ align: patch.align, bullet: patch.bullet });
    return;
  }
  const ids = ctl.store.selection.shapeIds;
  ctl.store.applySlide(label, (slide) => {
    for (const s of slide.shapes) if (ids.includes(s.id)) applyParagraphFormat(s, patch);
  });
}

function stepSize(ctl: Ctl, direction: 1 | -1) {
  const editorSize =
    typeof document !== 'undefined' && ctl.textEditor ? selectionFontSize() : undefined;
  const current = editorSize ?? currentRun(ctl)?.size ?? 18;
  const next =
    direction > 0
      ? (FONT_SIZES.find((s) => s > current) ?? current + 8)
      : ([...FONT_SIZES].reverse().find((s) => s < current) ?? Math.max(1, current - 1));
  formatRuns(ctl, direction > 0 ? 'Increase Font Size' : 'Decrease Font Size', { size: next });
}

function selectionFontSize(): number | undefined {
  const node = document.getSelection()?.anchorNode;
  const el = node && (node.nodeType === 1 ? (node as Element) : node.parentElement);
  if (!el) return undefined;
  const px = parseFloat(getComputedStyle(el).fontSize);
  return Number.isFinite(px) ? px : undefined;
}

export function insertShape(ctl: Ctl, geometry: Geometry | 'arrow') {
  const linear = geometry === 'line' || geometry === 'arrow';
  const box = ctl.centred(linear ? 200 : 160, linear ? 0 : 110);
  const shape = geometry === 'arrow' ? createArrow(box) : createAutoShape(geometry, box);
  ctl.insertShapes(`Insert ${shape.name}`, [shape]);
}

export function insertTable(ctl: Ctl, rows: number, cols: number) {
  const w = Math.min(ctl.deck.size.width * 0.8, cols * 140);
  const table = createTable(rows, cols, ctl.centred(w, rows * 32));
  ctl.insertShapes('Insert Table', [table]);
}

function zOrder(id: string, label: string, order: ZOrder, shortcut?: string): Command<Ctl> {
  return {
    id,
    label,
    shortcut,
    isEnabled: hasShapes,
    run: (ctl) => {
      const ids = ctl.store.selection.shapeIds;
      ctl.store.applySlide(label, (slide) => reorderShapes(slide, ids, order));
    },
  };
}

function alignCommand(mode: AlignMode, label: string): Command<Ctl> {
  return {
    id: `arrange.align.${mode}`,
    label,
    isEnabled: hasShapes,
    run: (ctl) => {
      const ids = ctl.store.selection.shapeIds;
      ctl.store.applySlide(label, (slide, deck) => alignShapes(deck, slide, ids, mode));
    },
  };
}

export function newSlide(ctl: Ctl, layout?: LayoutId) {
  ctl.stopEditing();
  const current = ctl.store.currentSlide;
  const index = current ? slideIndex(ctl.deck, current.id) : -1;
  const chosen: LayoutId =
    layout ?? (current?.layout === 'title' || !current ? 'titleContent' : current.layout);
  const slide = ctl.store.apply('New Slide', (deck) => addSlide(deck, chosen, index));
  ctl.selectSlide(slide.id);
}

function deleteTargetSlides(ctl: Ctl) {
  const ids = ctl.targetSlideIds;
  const first = Math.min(...ids.map((id) => slideIndex(ctl.deck, id)));
  ctl.store.apply('Delete Slide', (deck) => deleteSlides(deck, ids));
  const next = ctl.deck.slides[Math.min(first, ctl.deck.slides.length - 1)];
  if (next) ctl.selectSlide(next.id);
  else ctl.setUi({ slideIds: [] });
}

function duplicateTargetSlides(ctl: Ctl) {
  const ids = ctl.targetSlideIds;
  const copies = ctl.store.apply('Duplicate Slide', (deck) => duplicateSlides(deck, ids));
  if (copies[0]) {
    ctl.store.select({ slideId: copies.at(-1), shapeIds: [] });
    ctl.setUi({ slideIds: copies });
  }
}

export function setTransition(ctl: Ctl, type: TransitionType, all = false) {
  const targets = all ? ctl.deck.slides.map((s) => s.id) : ctl.targetSlideIds;
  const current = ctl.store.currentSlide?.transition;
  ctl.store.apply('Transition', (deck) => {
    for (const slide of deck.slides) {
      if (!targets.includes(slide.id)) continue;
      if (type === 'none') delete slide.transition;
      else {
        const duration = current?.duration ?? (type === 'fade' ? 700 : 1000);
        slide.transition = { type, duration };
        const dir = current?.type === type ? current.direction : undefined;
        if (dir) slide.transition.direction = dir;
        else if (type === 'push') slide.transition.direction = 'u';
        else if (type === 'wipe') slide.transition.direction = 'l';
        else if (type === 'split') slide.transition.direction = 'vert-out';
      }
    }
  });
}

export function setAnimation(ctl: Ctl, kind: 'entrance' | 'exit', effect: AnimationEffect) {
  const ids = ctl.store.selection.shapeIds;
  ctl.store.applySlide('Animation', (slide) => {
    for (const id of ids) {
      const existing = slide.animations.find((a) => a.shapeId === id && a.kind === kind);
      setShapeAnimation(slide, id, {
        kind,
        effect,
        trigger: existing?.trigger ?? 'onClick',
        duration: existing?.duration ?? (effect === 'appear' ? 500 : 500),
        ...(effect === 'fly' ? { direction: existing?.direction ?? 'd' } : {}),
      });
    }
  });
}

/** Builds the command registry shared by the ribbon, shortcuts, menus and palette. */
export function buildRegistry(): CommandRegistry<Ctl> {
  const r = new CommandRegistry<Ctl>();
  const commands: Command<Ctl>[] = [
    // File
    { id: 'file.save', label: 'Save', shortcut: 'Mod+S', run: (ctl) => ctl.save(false) },
    { id: 'file.saveAs', label: 'Save As', shortcut: 'F12', run: (ctl) => ctl.save(true) },
    {
      id: 'file.exportPdf',
      label: 'Export to PDF / Print',
      shortcut: 'Mod+P',
      keywords: ['pdf', 'print'],
      run: (ctl) => ctl.exportPdf(),
    },
    {
      id: 'app.file',
      label: 'File',
      run: (ctl) => ctl.setUi({ backstage: true, backstagePage: 'info' }),
    },
    {
      id: 'app.search',
      label: 'Search Commands',
      shortcut: 'Alt+Q',
      run: (ctl) => ctl.setUi({ palette: true }),
    },
    // Edit
    {
      id: 'edit.undo',
      label: 'Undo',
      shortcut: 'Mod+Z',
      isEnabled: (ctl) => ctl.store.undo.canUndo || !!ctl.textEditor,
      run: (ctl) => {
        ctl.stopEditing();
        ctl.store.undo.undo();
      },
    },
    {
      id: 'edit.redo',
      label: 'Redo',
      shortcut: 'Mod+Y',
      isEnabled: (ctl) => ctl.store.undo.canRedo,
      run: (ctl) => {
        ctl.stopEditing();
        ctl.store.undo.redo();
      },
    },
    {
      id: 'edit.cut',
      label: 'Cut',
      shortcut: 'Mod+X',
      isEnabled: hasShapes,
      run: (ctl) => ctl.cut(),
    },
    {
      id: 'edit.copy',
      label: 'Copy',
      shortcut: 'Mod+C',
      isEnabled: hasShapes,
      run: (ctl) => void ctl.copy(),
    },
    {
      id: 'edit.paste',
      label: 'Paste',
      shortcut: 'Mod+V',
      isEnabled: (ctl) => ctl.canPaste && hasSlide(ctl),
      run: (ctl) => ctl.paste(),
    },
    {
      id: 'edit.duplicate',
      label: 'Duplicate',
      shortcut: 'Mod+D',
      run: (ctl) => (ctl.hasSelection ? ctl.duplicateShapes() : duplicateTargetSlides(ctl)),
    },
    {
      id: 'edit.delete',
      label: 'Delete',
      shortcut: 'Delete',
      run: (ctl) => {
        if (ctl.hasSelection) {
          const ids = ctl.store.selection.shapeIds;
          ctl.store.applySlide('Delete', (slide) => deleteShapes(slide, ids));
        } else if (ctl.deck.slides.length) deleteTargetSlides(ctl);
      },
    },
    {
      id: 'edit.selectAll',
      label: 'Select All',
      shortcut: 'Mod+A',
      isEnabled: hasSlide,
      run: (ctl) => ctl.selectShapes(ctl.store.currentSlide!.shapes.map((s) => s.id)),
    },
    // Slides
    {
      id: 'slide.new',
      label: 'New Slide',
      shortcut: 'Mod+M',
      keywords: ['add slide'],
      run: (ctl) => newSlide(ctl),
    },
    {
      id: 'slide.duplicate',
      label: 'Duplicate Slide',
      isEnabled: hasSlide,
      run: duplicateTargetSlides,
    },
    { id: 'slide.delete', label: 'Delete Slide', isEnabled: hasSlide, run: deleteTargetSlides },
    {
      id: 'slide.hide',
      label: 'Hide Slide',
      isEnabled: hasSlide,
      isChecked: (ctl) => !!ctl.store.currentSlide?.hidden,
      run: (ctl) => {
        const ids = ctl.targetSlideIds;
        const hide = !ctl.store.currentSlide?.hidden;
        ctl.store.apply('Hide Slide', (deck) => {
          for (const s of deck.slides) if (ids.includes(s.id)) s.hidden = hide || undefined;
          for (const s of deck.slides) if (!s.hidden) delete s.hidden;
        });
      },
    },
    {
      id: 'slide.reset',
      label: 'Reset',
      isEnabled: hasSlide,
      run: (ctl) => {
        const ids = ctl.targetSlideIds;
        ctl.store.apply('Reset Slide', (deck) => ids.forEach((id) => resetSlide(deck, id)));
      },
    },
    ...LAYOUTS.flatMap((layout): Command<Ctl>[] => [
      {
        id: `slide.layout.${layout.id}`,
        label: `Layout: ${layout.name}`,
        isEnabled: hasSlide,
        isChecked: (ctl) => ctl.store.currentSlide?.layout === layout.id,
        run: (ctl) => {
          const ids = ctl.targetSlideIds;
          ctl.store.apply('Layout', (deck) => ids.forEach((id) => setLayout(deck, id, layout.id)));
        },
      },
      {
        id: `slide.new.${layout.id}`,
        label: `New Slide: ${layout.name}`,
        run: (ctl) => newSlide(ctl, layout.id),
      },
    ]),
    // Font
    toggle('format.bold', 'Bold', 'bold', 'Mod+B'),
    toggle('format.italic', 'Italic', 'italic', 'Mod+I'),
    toggle('format.underline', 'Underline', 'underline', 'Mod+U'),
    toggle('format.strike', 'Strikethrough', 'strike'),
    {
      id: 'format.grow',
      label: 'Increase Font Size',
      shortcut: 'Mod+Shift+>',
      isEnabled: (ctl) => !!ctl.textEditor || hasShapes(ctl),
      run: (ctl) => stepSize(ctl, 1),
    },
    {
      id: 'format.shrink',
      label: 'Decrease Font Size',
      shortcut: 'Mod+Shift+<',
      isEnabled: (ctl) => !!ctl.textEditor || hasShapes(ctl),
      run: (ctl) => stepSize(ctl, -1),
    },
    {
      id: 'format.clear',
      label: 'Clear All Formatting',
      shortcut: 'Mod+Space',
      isEnabled: hasShapes,
      run: (ctl) => {
        ctl.stopEditing();
        const clear: RunFormat = {
          bold: undefined,
          italic: undefined,
          underline: undefined,
          strike: undefined,
          size: undefined,
          font: undefined,
          color: undefined,
        };
        const ids = ctl.store.selection.shapeIds;
        ctl.store.applySlide('Clear Formatting', (slide) => {
          for (const s of slide.shapes) if (ids.includes(s.id)) applyRunFormat(s, clear);
        });
      },
    },
    // Paragraph
    ...(['left', 'center', 'right', 'justify'] as const).map((align): Command<Ctl> => ({
      id: `format.align.${align}`,
      label: { left: 'Align Left', center: 'Center', right: 'Align Right', justify: 'Justify' }[
        align
      ],
      shortcut: { left: 'Mod+L', center: 'Mod+E', right: 'Mod+R', justify: 'Mod+J' }[align],
      isEnabled: (ctl) => !!ctl.textEditor || hasShapes(ctl),
      isChecked: (ctl) => currentParagraph(ctl)?.align === align,
      run: (ctl) => paragraphFormat(ctl, 'Align', { align }),
    })),
    {
      id: 'format.bullets',
      label: 'Bullets',
      isEnabled: (ctl) => !!ctl.textEditor || hasShapes(ctl),
      isChecked: (ctl) => currentParagraph(ctl)?.bullet === 'bullet',
      run: (ctl) =>
        paragraphFormat(ctl, 'Bullets', {
          bullet: currentParagraph(ctl)?.bullet === 'bullet' ? 'none' : 'bullet',
        }),
    },
    {
      id: 'format.numbering',
      label: 'Numbering',
      isEnabled: (ctl) => !!ctl.textEditor || hasShapes(ctl),
      isChecked: (ctl) => currentParagraph(ctl)?.bullet === 'number',
      run: (ctl) =>
        paragraphFormat(ctl, 'Numbering', {
          bullet: currentParagraph(ctl)?.bullet === 'number' ? 'none' : 'number',
        }),
    },
    ...([1, -1] as const).map((delta): Command<Ctl> => ({
      id: delta > 0 ? 'format.indent' : 'format.outdent',
      label: delta > 0 ? 'Increase List Level' : 'Decrease List Level',
      isEnabled: (ctl) => !!ctl.textEditor || hasShapes(ctl),
      run: (ctl) => {
        if (ctl.textEditor) return ctl.textEditor.paragraph({ levelDelta: delta });
        const ids = ctl.store.selection.shapeIds;
        ctl.store.applySlide('List Level', (slide) => {
          for (const s of slide.shapes) if (ids.includes(s.id)) changeIndent(s, delta);
        });
      },
    })),
    // Insert
    {
      id: 'insert.textBox',
      label: 'Text Box',
      isEnabled: hasSlide,
      run: (ctl) => {
        const box = createTextBox(ctl.centred(320, 48));
        ctl.insertShapes('Insert Text Box', [box]);
        ctl.startEditing({ shapeId: box.id });
      },
    },
    ...GEOMETRIES.map((g): Command<Ctl> => ({
      id: `insert.shape.${g.id}`,
      label: `Shape: ${g.label}`,
      keywords: ['insert', 'draw'],
      isEnabled: hasSlide,
      run: (ctl) => insertShape(ctl, g.id),
    })),
    {
      id: 'insert.picture',
      label: 'Pictures',
      keywords: ['image', 'photo'],
      isEnabled: hasSlide,
      run: (ctl) => ctl.pickPicture(),
    },
    {
      id: 'insert.table',
      label: 'Insert Table…',
      keywords: ['grid'],
      isEnabled: hasSlide,
      run: (ctl) => ctl.setUi({ tableDialog: true }),
    },
    // Arrange
    zOrder('arrange.forward', 'Bring Forward', 'forward', 'Mod+]'),
    zOrder('arrange.backward', 'Send Backward', 'backward', 'Mod+['),
    zOrder('arrange.front', 'Bring to Front', 'front', 'Mod+Shift+}'),
    zOrder('arrange.back', 'Send to Back', 'back', 'Mod+Shift+{'),
    {
      id: 'arrange.group',
      label: 'Group',
      shortcut: 'Mod+G',
      isEnabled: (ctl) => ctl.store.selection.shapeIds.length > 1,
      run: (ctl) => {
        const ids = ctl.store.selection.shapeIds;
        const id = ctl.store.applySlide('Group', (slide) => groupShapes(slide, ids));
        if (id) ctl.selectShapes([id]);
      },
    },
    {
      id: 'arrange.ungroup',
      label: 'Ungroup',
      shortcut: 'Mod+Shift+G',
      isEnabled: (ctl) => ctl.selectedShapes.some((s) => s.type === 'group'),
      run: (ctl) => {
        const ids = ctl.store.selection.shapeIds;
        const members = ctl.store.applySlide('Ungroup', (slide) => ungroupShapes(slide, ids));
        if (members) ctl.selectShapes(members);
      },
    },
    alignCommand('left', 'Align Left Edges'),
    alignCommand('center', 'Align Centers'),
    alignCommand('right', 'Align Right Edges'),
    alignCommand('top', 'Align Top Edges'),
    alignCommand('middle', 'Align Middles'),
    alignCommand('bottom', 'Align Bottom Edges'),
    ...(['h', 'v'] as const).map((axis): Command<Ctl> => ({
      id: `arrange.distribute.${axis}`,
      label: axis === 'h' ? 'Distribute Horizontally' : 'Distribute Vertically',
      isEnabled: (ctl) => ctl.store.selection.shapeIds.length > 2,
      run: (ctl) => {
        const ids = ctl.store.selection.shapeIds;
        ctl.store.applySlide('Distribute', (slide) => distributeShapes(slide, ids, axis));
      },
    })),
    // Design
    ...THEMES.map((theme): Command<Ctl> => ({
      id: `design.theme.${theme.id}`,
      label: `Theme: ${theme.name}`,
      isChecked: (ctl) => ctl.deck.theme.id === theme.id,
      run: (ctl) =>
        ctl.store.apply('Theme', (deck) => {
          deck.theme = structuredClone(theme);
          dropDesign(deck);
        }),
    })),
    {
      id: 'design.size.16x9',
      label: 'Widescreen (16:9)',
      isChecked: (ctl) => ctl.deck.size.width / ctl.deck.size.height > 1.5,
      run: (ctl) => ctl.store.apply('Slide Size', (deck) => setSlideSize(deck, SLIDE_16_9)),
    },
    {
      id: 'design.size.4x3',
      label: 'Standard (4:3)',
      isChecked: (ctl) => ctl.deck.size.width / ctl.deck.size.height < 1.5,
      run: (ctl) => ctl.store.apply('Slide Size', (deck) => setSlideSize(deck, SLIDE_4_3)),
    },
    // Transitions
    ...TRANSITIONS.map((t): Command<Ctl> => ({
      id: `transition.${t.id}`,
      label: `Transition: ${t.label}`,
      isEnabled: hasSlide,
      isChecked: (ctl) => (ctl.store.currentSlide?.transition?.type ?? 'none') === t.id,
      run: (ctl) => setTransition(ctl, t.id),
    })),
    {
      id: 'transition.applyAll',
      label: 'Apply To All',
      isEnabled: hasSlide,
      run: (ctl) => setTransition(ctl, ctl.store.currentSlide?.transition?.type ?? 'none', true),
    },
    // Animations
    {
      id: 'animation.none',
      label: 'Remove Animation',
      isEnabled: (ctl) =>
        !!ctl.store.currentSlide?.animations.some((a) =>
          ctl.store.selection.shapeIds.includes(a.shapeId),
        ),
      run: (ctl) => {
        const ids = ctl.store.selection.shapeIds;
        ctl.store.applySlide('Remove Animation', (slide) => {
          slide.animations = slide.animations.filter((a) => !ids.includes(a.shapeId));
        });
      },
    },
    ...EFFECTS.flatMap((e): Command<Ctl>[] =>
      (['entrance', 'exit'] as const).map((kind) => ({
        id: `animation.${kind}.${e.effect}`,
        label: `${kind === 'entrance' ? 'Entrance' : 'Exit'}: ${kind === 'entrance' ? e.entrance : e.exit}`,
        isEnabled: hasShapes,
        isChecked: (ctl) =>
          !!ctl.store.currentSlide?.animations.some(
            (a) =>
              a.kind === kind &&
              a.effect === e.effect &&
              ctl.store.selection.shapeIds.includes(a.shapeId),
          ),
        run: (ctl) => setAnimation(ctl, kind, e.effect),
      })),
    ),
    ...([-1, 1] as const).map((delta): Command<Ctl> => ({
      id: delta < 0 ? 'animation.earlier' : 'animation.later',
      label: delta < 0 ? 'Move Earlier' : 'Move Later',
      isEnabled: (ctl) => !!selectedAnimation(ctl),
      run: (ctl) => {
        const anim = selectedAnimation(ctl)!;
        ctl.store.applySlide('Reorder Animation', (slide) => {
          const i = slide.animations.findIndex((a) => a.id === anim.id);
          const j = i + delta;
          if (i < 0 || j < 0 || j >= slide.animations.length) return;
          [slide.animations[i], slide.animations[j]] = [slide.animations[j]!, slide.animations[i]!];
        });
      },
    })),
    // Slide show
    {
      id: 'show.fromBeginning',
      label: 'From Beginning',
      shortcut: 'F5',
      keywords: ['slide show', 'present'],
      run: (ctl) => ctl.startShow(false),
    },
    {
      id: 'show.fromCurrent',
      label: 'From Current Slide',
      shortcut: 'Shift+F5',
      keywords: ['slide show', 'present'],
      run: (ctl) => ctl.startShow(true),
    },
    {
      id: 'show.presenter',
      label: 'Presenter View',
      shortcut: 'Alt+F5',
      run: (ctl) => {
        ctl.startShow(true);
        if (ctl.ui.show) ctl.setUi({ show: { ...ctl.ui.show, presenter: true } });
      },
    },
    // View
    ...(
      [
        ['normal', 'Normal'],
        ['sorter', 'Slide Sorter'],
        ['notes', 'Notes Page'],
      ] as const
    ).map(([view, label]): Command<Ctl> => ({
      id: `view.${view}`,
      label,
      isChecked: (ctl) => ctl.ui.view === view,
      run: (ctl) => {
        ctl.stopEditing();
        ctl.setUi({ view });
      },
    })),
    {
      id: 'view.fit',
      label: 'Fit to Window',
      isChecked: (ctl) => ctl.ui.zoom === null,
      run: (ctl) => ctl.setUi({ zoom: null }),
    },
    {
      id: 'view.zoomIn',
      label: 'Zoom In',
      run: (ctl) =>
        ctl.setUi({ zoom: Math.min(400, Math.round(ctl.ui.effectiveZoom / 10) * 10 + 10) }),
    },
    {
      id: 'view.zoomOut',
      label: 'Zoom Out',
      run: (ctl) =>
        ctl.setUi({ zoom: Math.max(10, Math.round(ctl.ui.effectiveZoom / 10) * 10 - 10) }),
    },
  ];
  for (const c of commands) r.register(c);
  return r;
}

/** The selected shape's first animation (for reorder / timing controls). */
export function selectedAnimation(ctl: Ctl) {
  const slide = ctl.store.currentSlide;
  const id = ctl.store.selection.shapeIds[0];
  return id ? slide?.animations.find((a) => a.shapeId === id) : undefined;
}

/** Commands that stay active while typing in a text box (the rest are left to the editor). */
export const TEXT_EDITING_COMMANDS = new Set([
  'file.save',
  'file.saveAs',
  'file.exportPdf',
  'app.search',
  'edit.undo',
  'edit.redo',
  'format.bold',
  'format.italic',
  'format.underline',
  'format.grow',
  'format.shrink',
  'format.align.left',
  'format.align.center',
  'format.align.right',
  'format.align.justify',
  'slide.new',
  'show.fromBeginning',
  'show.fromCurrent',
  'show.presenter',
]);
