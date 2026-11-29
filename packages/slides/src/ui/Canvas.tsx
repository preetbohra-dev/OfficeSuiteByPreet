import {
  useEffect,
  useLayoutEffect,
  useRef,
  useState,
  type KeyboardEvent as ReactKeyboardEvent,
  type MouseEvent as ReactMouseEvent,
  type PointerEvent as ReactPointerEvent,
} from 'react';
import type { MenuItemDef } from '@workdeck/ui';
import {
  boundsOf,
  center,
  containsPoint,
  HANDLES,
  handleFraction,
  intersects,
  rectFromPoints,
  resizeBox,
  rotatePoint,
  rotationTowards,
  unionBounds,
  type Box,
  type Handle,
  type Point,
  type RotatedBox,
} from '../model/geometry';
import { LAYOUTS } from '../model/layouts';
import { getShape, moveShapes, setShapeBox } from '../model/ops';
import { snapBox, type Guide } from '../model/snap';
import type { Presentation, Shape, Slide } from '../model/types';
import { SlideView } from '../render/SlideView';
import { buildSteps } from '../show/state';
import { newSlide } from './commands';
import type { SlidesController } from './controller';
import type { ContextMenuState } from './ContextMenu';
import { TextEditor } from './TextEditor';

type Drag =
  | {
      mode: 'move';
      start: Point;
      ids: string[];
      moved: boolean;
      clickedId: string;
      wasSelected: boolean;
      dx: number;
      dy: number;
    }
  | { mode: 'resize'; id: string; handle: Handle; orig: RotatedBox; box?: RotatedBox }
  | { mode: 'rotate'; id: string; orig: RotatedBox; rotation?: number }
  | { mode: 'marquee'; start: Point; end: Point; additive: string[] };

interface Preview {
  slide: Slide;
  guides: Guide[];
  marquee?: Box;
}

export interface CanvasProps {
  ctl: SlidesController;
  deck: Presentation;
  slide: Slide | undefined;
  selection: string[];
  zoom: number | null;
  showAnimationOrder: boolean;
  onContextMenu(menu: ContextMenuState): void;
}

const NUDGE = 6;

function textEditable(shape: Shape): boolean {
  return (shape.type === 'shape' && shape.geometry !== 'line') || shape.type === 'table';
}

function tableCellAt(shape: Shape, p: Point): [number, number] | undefined {
  if (shape.type !== 'table') return undefined;
  const local = rotatePoint(p, center(shape), -shape.rotation);
  let y = shape.y;
  for (let r = 0; r < shape.rows.length; r++) {
    const h = shape.rows[r]!.height;
    if (local.y >= y && local.y <= y + h) {
      let x = shape.x;
      for (let c = 0; c < shape.columns.length; c++) {
        const w = shape.columns[c]!;
        if (local.x >= x && local.x <= x + w) return [r, c];
        x += w;
      }
    }
    y += h;
  }
  return [0, 0];
}

/** The editing surface: the slide scaled to fit, with selection, handles and guides. */
export function Canvas({
  ctl,
  deck,
  slide,
  selection,
  zoom,
  showAnimationOrder,
  onContextMenu,
}: CanvasProps) {
  const scrollRef = useRef<HTMLDivElement>(null);
  const stageRef = useRef<HTMLDivElement>(null);
  const [fit, setFit] = useState(1);
  const drag = useRef<Drag | null>(null);
  const [preview, setPreview] = useState<Preview | null>(null);
  const { width: W, height: H } = deck.size;
  const scale = zoom === null ? fit : zoom / 100;
  const editing = ctl.ui.editing;

  useLayoutEffect(() => {
    const el = scrollRef.current;
    if (!el) return;
    const measure = () => {
      const w = el.clientWidth - 48;
      const h = el.clientHeight - 48;
      if (w > 0 && h > 0) setFit(Math.max(0.05, Math.min(w / W, h / H)));
    };
    measure();
    if (typeof ResizeObserver === 'undefined') return;
    const ro = new ResizeObserver(measure);
    ro.observe(el);
    return () => ro.disconnect();
  }, [W, H]);

  useEffect(() => {
    const z = Math.round(scale * 100);
    if (ctl.ui.effectiveZoom !== z) ctl.setUi({ effectiveZoom: z });
  }, [ctl, scale]);

  if (!slide) {
    return (
      <div className="wd-sl-canvas wd-sl-canvas--empty" ref={scrollRef}>
        <button type="button" className="wd-button" onClick={() => newSlide(ctl)}>
          Click to add first slide
        </button>
      </div>
    );
  }

  const shown = preview?.slide ?? slide;

  const toSlide = (e: { clientX: number; clientY: number }): Point => {
    const r = stageRef.current!.getBoundingClientRect();
    return { x: (e.clientX - r.left) / scale, y: (e.clientY - r.top) / scale };
  };

  const hitTest = (p: Point): Shape | undefined => {
    const tol = 5 / scale;
    for (let i = slide.shapes.length - 1; i >= 0; i--) {
      const s = slide.shapes[i]!;
      if (containsPoint(s, p, tol)) return s;
    }
    return undefined;
  };

  const onPointerDown = (e: ReactPointerEvent<HTMLDivElement>) => {
    if (e.button !== 0) return;
    stageRef.current?.focus({ preventScroll: true });
    const p = toSlide(e);
    const handleEl = (e.target as Element).closest?.('[data-handle]');
    if (handleEl && selection.length === 1) {
      const shape = getShape(slide, selection[0]!);
      if (shape) {
        const orig = { x: shape.x, y: shape.y, w: shape.w, h: shape.h, rotation: shape.rotation };
        const handle = handleEl.getAttribute('data-handle')!;
        drag.current =
          handle === 'rotate'
            ? { mode: 'rotate', id: shape.id, orig }
            : { mode: 'resize', id: shape.id, handle: handle as Handle, orig };
        e.currentTarget.setPointerCapture?.(e.pointerId);
        return;
      }
    }
    if (editing) ctl.stopEditing();
    const hit = hitTest(p);
    const additive = e.shiftKey || e.ctrlKey || e.metaKey;
    if (hit) {
      const wasSelected = selection.includes(hit.id);
      let ids = selection;
      if (additive) {
        ids = wasSelected ? selection.filter((id) => id !== hit.id) : [...selection, hit.id];
        ctl.selectShapes(ids);
      } else if (!wasSelected) {
        ids = [hit.id];
        ctl.selectShapes(ids);
      }
      if (ids.includes(hit.id)) {
        drag.current = {
          mode: 'move',
          start: p,
          ids,
          moved: false,
          clickedId: hit.id,
          wasSelected: wasSelected && !additive,
          dx: 0,
          dy: 0,
        };
      }
    } else {
      if (!additive) ctl.selectShapes([]);
      drag.current = { mode: 'marquee', start: p, end: p, additive: additive ? selection : [] };
    }
    e.currentTarget.setPointerCapture?.(e.pointerId);
  };

  const onPointerMove = (e: ReactPointerEvent<HTMLDivElement>) => {
    const d = drag.current;
    if (!d) return;
    const p = toSlide(e);
    if (d.mode === 'move') {
      let dx = p.x - d.start.x;
      let dy = p.y - d.start.y;
      if (!d.moved && Math.hypot(dx, dy) * scale < 3) return;
      d.moved = true;
      if (e.shiftKey) {
        // Constrain to the dominant axis.
        if (Math.abs(dx) > Math.abs(dy)) dy = 0;
        else dx = 0;
      }
      const moving = slide.shapes.filter((s) => d.ids.includes(s.id));
      const others = slide.shapes.filter((s) => !d.ids.includes(s.id)).map((s) => boundsOf(s));
      const bounds = unionBounds(moving.map((s) => boundsOf(s)))!;
      const snap = e.altKey
        ? { dx: 0, dy: 0, guides: [] }
        : snapBox({ ...bounds, x: bounds.x + dx, y: bounds.y + dy }, deck.size, others, 6 / scale);
      d.dx = dx + snap.dx;
      d.dy = dy + snap.dy;
      const next = structuredClone(slide);
      moveShapes(next, d.ids, d.dx, d.dy);
      setPreview({ slide: next, guides: snap.guides });
    } else if (d.mode === 'resize') {
      d.box = resizeBox(d.orig, d.handle, p, e.shiftKey);
      const next = structuredClone(slide);
      setShapeBox(next, d.id, d.box);
      setPreview({ slide: next, guides: [] });
    } else if (d.mode === 'rotate') {
      d.rotation = rotationTowards(d.orig, p, e.shiftKey);
      const next = structuredClone(slide);
      setShapeBox(next, d.id, { ...d.orig, rotation: d.rotation });
      setPreview({ slide: next, guides: [] });
    } else {
      d.end = p;
      setPreview({ slide, guides: [], marquee: rectFromPoints(d.start, d.end) });
    }
  };

  const onPointerUp = (e: ReactPointerEvent<HTMLDivElement>) => {
    const d = drag.current;
    drag.current = null;
    setPreview(null);
    if (!d) return;
    if (d.mode === 'move') {
      if (d.moved && (d.dx || d.dy)) {
        ctl.store.applySlide('Move', (s) => moveShapes(s, d.ids, d.dx, d.dy));
      } else if (!d.moved && d.wasSelected && d.ids.length === 1) {
        const shape = getShape(slide, d.clickedId);
        if (shape && textEditable(shape)) {
          ctl.startEditing({ shapeId: shape.id, cell: tableCellAt(shape, toSlide(e)) });
        }
      }
    } else if (d.mode === 'resize' && d.box) {
      const box = d.box;
      ctl.store.applySlide('Resize', (s) => setShapeBox(s, d.id, box));
    } else if (d.mode === 'rotate' && d.rotation !== undefined) {
      const rotation = d.rotation;
      ctl.store.applySlide('Rotate', (s) => setShapeBox(s, d.id, { ...d.orig, rotation }));
    } else if (d.mode === 'marquee') {
      const rect = rectFromPoints(d.start, d.end);
      if (rect.w * scale < 3 && rect.h * scale < 3) return;
      const inside = slide.shapes
        .filter((s) => {
          const b = boundsOf(s);
          return (
            intersects(rect, b) &&
            b.x >= rect.x &&
            b.y >= rect.y &&
            b.x + b.w <= rect.x + rect.w &&
            b.y + b.h <= rect.y + rect.h
          );
        })
        .map((s) => s.id);
      ctl.selectShapes([...new Set([...d.additive, ...inside])]);
    }
  };

  const onDoubleClick = (e: ReactMouseEvent) => {
    const p = toSlide(e);
    const hit = hitTest(p);
    if (hit && textEditable(hit)) ctl.startEditing({ shapeId: hit.id, cell: tableCellAt(hit, p) });
  };

  const onKeyDown = (e: ReactKeyboardEvent) => {
    if (editing || e.defaultPrevented) return;
    const ids = selection;
    const arrows: Record<string, [number, number]> = {
      ArrowLeft: [-1, 0],
      ArrowRight: [1, 0],
      ArrowUp: [0, -1],
      ArrowDown: [0, 1],
    };
    const dir = arrows[e.key];
    if (dir && ids.length) {
      e.preventDefault();
      const step = e.ctrlKey || e.metaKey ? 1 : NUDGE;
      ctl.store.applySlide(
        'Nudge',
        (s) => moveShapes(s, ids, dir[0] * step, dir[1] * step),
        'nudge',
      );
    } else if (e.key === 'Tab' && slide.shapes.length) {
      e.preventDefault();
      const i = slide.shapes.findIndex((s) => s.id === ids[0]);
      const n = slide.shapes.length;
      const next = slide.shapes[(i + (e.shiftKey ? n - 1 : 1) + (i < 0 ? n : 0)) % n]!;
      ctl.selectShapes([next.id]);
    } else if (e.key === 'Escape' && ids.length) {
      e.preventDefault();
      ctl.selectShapes([]);
    } else if ((e.key === 'Enter' || e.key === 'F2') && ids.length === 1) {
      const shape = getShape(slide, ids[0]!);
      if (shape && textEditable(shape)) {
        e.preventDefault();
        ctl.startEditing({ shapeId: shape.id, cell: shape.type === 'table' ? [0, 0] : undefined });
      }
    }
  };

  const onContext = (e: ReactMouseEvent) => {
    e.preventDefault();
    const p = toSlide(e);
    const hit = hitTest(p);
    if (hit && !selection.includes(hit.id)) ctl.selectShapes([hit.id]);
    const items: MenuItemDef[] = hit
      ? [
          { id: 'cut', command: 'edit.cut' },
          { id: 'copy', command: 'edit.copy' },
          { id: 'paste', command: 'edit.paste' },
          { type: 'separator' },
          ...(textEditable(hit)
            ? [
                {
                  id: 'edit-text',
                  label: 'Edit Text',
                  onSelect: () => ctl.startEditing({ shapeId: hit.id, cell: tableCellAt(hit, p) }),
                },
              ]
            : []),
          { id: 'dup', command: 'edit.duplicate' },
          { id: 'group', command: 'arrange.group' },
          { id: 'ungroup', command: 'arrange.ungroup' },
          { type: 'separator' },
          { id: 'front', command: 'arrange.front' },
          { id: 'forward', command: 'arrange.forward' },
          { id: 'backward', command: 'arrange.backward' },
          { id: 'back', command: 'arrange.back' },
          { type: 'separator' },
          { id: 'delete', command: 'edit.delete' },
        ]
      : [
          { id: 'paste', command: 'edit.paste' },
          { type: 'separator' },
          {
            id: 'layout',
            label: 'Layout',
            items: LAYOUTS.map((l) => ({
              id: l.id,
              command: `slide.layout.${l.id}`,
              label: l.name,
            })),
          },
          { id: 'reset', command: 'slide.reset', label: 'Reset Slide' },
          { id: 'new', command: 'slide.new' },
        ];
    onContextMenu({ x: e.clientX, y: e.clientY, items });
  };

  const px = (n: number) => n / scale;
  const selectedShapes = selection.map((id) => getShape(shown, id)).filter((s): s is Shape => !!s);
  const single = selectedShapes.length === 1 && !editing ? selectedShapes[0] : undefined;
  const animOrder = showAnimationOrder
    ? buildSteps(slide).flatMap((step, i) => step.map((t) => ({ id: t.animation.shapeId, n: i })))
    : [];

  return (
    <div className="wd-sl-canvas" ref={scrollRef}>
      <div
        className="wd-sl-stage"
        ref={stageRef}
        tabIndex={0}
        role="application"
        aria-roledescription="slide editor"
        aria-label="Slide editing area"
        style={{ width: W * scale, height: H * scale }}
        onPointerDown={onPointerDown}
        onPointerMove={onPointerMove}
        onPointerUp={onPointerUp}
        onPointerCancel={() => {
          drag.current = null;
          setPreview(null);
        }}
        onDoubleClick={onDoubleClick}
        onKeyDown={onKeyDown}
        onContextMenu={onContext}
      >
        <SlideView
          slide={shown}
          deck={deck}
          media={ctl.store.media}
          label={`Slide ${deck.slides.findIndex((x) => x.id === shown.id) + 1}`}
          prompts
          editingId={editing?.cell ? undefined : editing?.shapeId}
          style={{ width: '100%', height: '100%', display: 'block' }}
        />
        <svg
          className="wd-sl-overlay"
          viewBox={`0 0 ${W} ${H}`}
          style={{ width: '100%', height: '100%' }}
          aria-hidden="true"
        >
          {selectedShapes.map((s) => (
            <g
              key={s.id}
              transform={
                s.rotation ? `rotate(${s.rotation} ${s.x + s.w / 2} ${s.y + s.h / 2})` : undefined
              }
            >
              <rect
                x={s.x}
                y={s.y}
                width={Math.max(s.w, 0.01)}
                height={Math.max(s.h, 0.01)}
                className={editing?.shapeId === s.id ? 'wd-sl-sel wd-sl-sel--editing' : 'wd-sl-sel'}
                strokeWidth={px(1)}
                strokeDasharray={editing?.shapeId === s.id ? `${px(4)} ${px(3)}` : undefined}
              />
            </g>
          ))}
          {single && (
            <g
              transform={
                single.rotation
                  ? `rotate(${single.rotation} ${single.x + single.w / 2} ${single.y + single.h / 2})`
                  : undefined
              }
            >
              <line
                x1={single.x + single.w / 2}
                y1={single.y}
                x2={single.x + single.w / 2}
                y2={single.y - px(22)}
                className="wd-sl-handle-line"
                strokeWidth={px(1)}
              />
              <circle
                data-handle="rotate"
                className="wd-sl-handle wd-sl-handle--rotate"
                cx={single.x + single.w / 2}
                cy={single.y - px(22)}
                r={px(5)}
                strokeWidth={px(1)}
              >
                <title>Rotate (Shift snaps to 15°)</title>
              </circle>
              {HANDLES.map((h) => {
                const f = handleFraction(h);
                return (
                  <rect
                    key={h}
                    data-handle={h}
                    className={`wd-sl-handle wd-sl-handle--${h}`}
                    x={single.x + f.x * single.w - px(4)}
                    y={single.y + f.y * single.h - px(4)}
                    width={px(8)}
                    height={px(8)}
                    strokeWidth={px(1)}
                  />
                );
              })}
            </g>
          )}
          {preview?.guides.map((g, i) =>
            g.axis === 'x' ? (
              <line
                key={i}
                className="wd-sl-guide"
                x1={g.pos}
                x2={g.pos}
                y1={g.from}
                y2={g.to}
                strokeWidth={px(1)}
              />
            ) : (
              <line
                key={i}
                className="wd-sl-guide"
                y1={g.pos}
                y2={g.pos}
                x1={g.from}
                x2={g.to}
                strokeWidth={px(1)}
              />
            ),
          )}
          {preview?.marquee && (
            <rect
              className="wd-sl-marquee"
              x={preview.marquee.x}
              y={preview.marquee.y}
              width={preview.marquee.w}
              height={preview.marquee.h}
              strokeWidth={px(1)}
            />
          )}
          {animOrder.map(({ id, n }, i) => {
            const s = getShape(shown, id);
            if (!s) return null;
            const b = boundsOf(s);
            const before = animOrder.slice(0, i).filter((a) => a.id === id).length;
            return (
              <g key={i} transform={`translate(${b.x - px(18) - before * px(16)} ${b.y})`}>
                <rect width={px(14)} height={px(14)} rx={px(2)} className="wd-sl-anim-badge" />
                <text
                  x={px(7)}
                  y={px(10.5)}
                  fontSize={px(10)}
                  textAnchor="middle"
                  className="wd-sl-anim-badge-text"
                >
                  {n}
                </text>
              </g>
            );
          })}
        </svg>
        {editing && (
          <TextEditor ctl={ctl} deck={deck} slide={slide} target={editing} scale={scale} />
        )}
      </div>
    </div>
  );
}
