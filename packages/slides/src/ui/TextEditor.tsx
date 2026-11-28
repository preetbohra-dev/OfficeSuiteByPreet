import { useEffect, useLayoutEffect, useRef } from 'react';
import { emptyText, getShape } from '../model/ops';
import type { AutoShape, Presentation, Slide, TableShape, TextBody } from '../model/types';
import { TEXT_INSET } from '../render/SlideView';
import {
  parseTextDom,
  textBodyHtml,
  textContainerStyle,
  type TextRenderContext,
} from '../render/textHtml';
import type { EditingTarget, SlidesController } from './controller';

interface Props {
  ctl: SlidesController;
  deck: Presentation;
  slide: Slide;
  target: EditingTarget;
  scale: number;
}

function cellBox(table: TableShape, [row, col]: [number, number]) {
  const x = table.columns.slice(0, col).reduce((a, b) => a + b, 0);
  const y = table.rows.slice(0, row).reduce((a, r) => a + r.height, 0);
  return {
    x: table.x + x,
    y: table.y + y,
    w: table.columns[col] ?? 0,
    h: table.rows[row]?.height ?? 0,
  };
}

function exec(command: string, value?: string): void {
  if (typeof document.execCommand === 'function') document.execCommand(command, false, value);
}

/** Blocks (paragraphs) touched by the current selection inside `root`. */
function selectedBlocks(root: HTMLElement): HTMLElement[] {
  const sel = document.getSelection();
  const blocks = [...root.children].filter((c): c is HTMLElement => c instanceof HTMLElement);
  if (!sel || sel.rangeCount === 0) return blocks;
  const range = sel.getRangeAt(0);
  const hit = blocks.filter((b) => range.intersectsNode(b));
  return hit.length ? hit : blocks;
}

/**
 * contenteditable over one text box (or table cell), scaled and rotated to sit exactly on
 * the shape. Typing writes back to the model (merged into one undo step per burst).
 */
export function TextEditor({ ctl, deck, slide, target, scale }: Props) {
  const ref = useRef<HTMLDivElement>(null);
  const shape = getShape(slide, target.shapeId);
  const isCell = shape?.type === 'table' && target.cell;
  const box = shape?.type === 'table' && target.cell ? cellBox(shape, target.cell) : shape;
  const textShape = shape?.type === 'shape' ? (shape as AutoShape) : null;
  const ctx: TextRenderContext = { theme: deck.theme, shape: textShape, layout: slide.layout };

  const bodyOf = (): TextBody | undefined => {
    const s = getShape(ctl.store.currentSlide!, target.shapeId);
    if (s?.type === 'shape') return s.text;
    if (s?.type === 'table' && target.cell)
      return s.rows[target.cell[0]]?.cells[target.cell[1]]?.text;
    return undefined;
  };

  const commit = () => {
    const root = ref.current;
    if (!root) return;
    const before = bodyOf();
    const next = parseTextDom(root, before);
    if (JSON.stringify(next) === JSON.stringify(before ?? emptyText())) return;
    ctl.store.applySlide(
      'Typing',
      (s) => {
        const sh = getShape(s, target.shapeId);
        if (sh?.type === 'shape') sh.text = next;
        else if (sh?.type === 'table' && target.cell) {
          const cell = sh.rows[target.cell[0]]?.cells[target.cell[1]];
          if (cell) cell.text = next;
        }
      },
      `typing:${target.shapeId}:${target.cell?.join(',') ?? ''}`,
    );
  };
  const commitRef = useRef(commit);
  commitRef.current = commit;

  // Fill the editor once; later renders must not touch the DOM the user is editing.
  useLayoutEffect(() => {
    const root = ref.current;
    if (!root) return;
    root.innerHTML = textBodyHtml(ctx, bodyOf());
    root.focus();
    const sel = document.getSelection();
    if (sel && typeof document.createRange === 'function') {
      const range = document.createRange();
      range.selectNodeContents(root);
      range.collapse(false);
      sel.removeAllRanges();
      sel.addRange(range);
    }
    exec('styleWithCSS', 'true');
  }, [target.shapeId, target.cell?.[0], target.cell?.[1]]);

  useEffect(() => {
    const sync = () => commitRef.current();
    ctl.textEditor = {
      inline: (command) => {
        exec(command);
        sync();
      },
      setFontSize: (size) => {
        exec('fontSize', '7');
        for (const font of ref.current?.querySelectorAll('font[size="7"]') ?? []) {
          const span = document.createElement('span');
          span.style.fontSize = `${size}px`;
          span.append(...font.childNodes);
          font.replaceWith(span);
        }
        // Chromium may also write `font-size: xxx-large` spans.
        for (const el of ref.current?.querySelectorAll<HTMLElement>('[style*="xxx-large"]') ?? []) {
          el.style.fontSize = `${size}px`;
        }
        sync();
      },
      setFontName: (font) => {
        exec('fontName', font);
        sync();
      },
      setColor: (color) => {
        exec('foreColor', color ?? '#000000');
        sync();
      },
      paragraph: ({ align, bullet, levelDelta }) => {
        const root = ref.current;
        if (!root) return;
        for (const p of selectedBlocks(root)) {
          if (align) {
            p.style.textAlign = align;
            p.dataset.align = align;
          }
          if (bullet) {
            p.dataset.b = bullet;
            p.className = `wd-sl-p wd-sl-b-${bullet}`;
          }
          if (levelDelta) {
            const level = Math.min(8, Math.max(0, Number(p.dataset.level ?? 0) + levelDelta));
            p.dataset.level = String(level);
            p.style.paddingLeft = level ? `${level * 36}px` : '';
          }
        }
        sync();
      },
      commit: sync,
    };
    return () => {
      sync();
      ctl.textEditor = null;
    };
  }, [ctl, target.shapeId, target.cell]);

  if (!shape || !box) return null;
  const style = textContainerStyle(ctx, bodyOf());
  const rotation = isCell ? 0 : shape.rotation;
  return (
    <div
      ref={ref}
      className={`wd-sl-text wd-sl-editor${isCell ? ' wd-sl-editor--cell' : ''}`}
      contentEditable
      suppressContentEditableWarning
      role="textbox"
      aria-multiline="true"
      aria-label="Text"
      spellCheck
      style={{
        ...style,
        width: box.w,
        height: box.h,
        padding: `${TEXT_INSET.y}px ${TEXT_INSET.x}px`,
        transform:
          `scale(${scale}) translate(${box.x}px, ${box.y}px) ` +
          `translate(${box.w / 2}px, ${box.h / 2}px) rotate(${rotation}deg) ` +
          `translate(${-box.w / 2}px, ${-box.h / 2}px)`,
        ...(isCell ? { justifyContent: 'center' } : {}),
      }}
      onInput={() => commitRef.current()}
      onPointerDown={(e) => e.stopPropagation()}
      onDoubleClick={(e) => e.stopPropagation()}
      onKeyDown={(e) => {
        if (e.key === 'Escape') {
          e.preventDefault();
          e.stopPropagation();
          ctl.stopEditing();
        } else if (e.key === 'Tab' && isCell && shape.type === 'table') {
          e.preventDefault();
          const [r, c] = target.cell!;
          const cols = shape.columns.length;
          const index = r * cols + c + (e.shiftKey ? -1 : 1);
          const max = shape.rows.length * cols;
          if (index >= 0 && index < max) {
            ctl.stopEditing();
            ctl.startEditing({ shapeId: shape.id, cell: [Math.floor(index / cols), index % cols] });
          }
        }
      }}
    />
  );
}
