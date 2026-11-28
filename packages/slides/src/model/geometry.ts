export interface Point {
  x: number;
  y: number;
}

export interface Box {
  x: number;
  y: number;
  w: number;
  h: number;
}

export interface RotatedBox extends Box {
  rotation: number;
}

export const rad = (deg: number) => (deg * Math.PI) / 180;

export function rotatePoint(p: Point, center: Point, degrees: number): Point {
  if (!degrees) return { ...p };
  const a = rad(degrees);
  const cos = Math.cos(a);
  const sin = Math.sin(a);
  const dx = p.x - center.x;
  const dy = p.y - center.y;
  return { x: center.x + dx * cos - dy * sin, y: center.y + dx * sin + dy * cos };
}

export function center(box: Box): Point {
  return { x: box.x + box.w / 2, y: box.y + box.h / 2 };
}

/** Axis-aligned bounds of a (possibly rotated) box. */
export function boundsOf(box: RotatedBox): Box {
  if (!box.rotation) return { x: box.x, y: box.y, w: box.w, h: box.h };
  const c = center(box);
  const corners = [
    { x: box.x, y: box.y },
    { x: box.x + box.w, y: box.y },
    { x: box.x + box.w, y: box.y + box.h },
    { x: box.x, y: box.y + box.h },
  ].map((p) => rotatePoint(p, c, box.rotation));
  const xs = corners.map((p) => p.x);
  const ys = corners.map((p) => p.y);
  const x = Math.min(...xs);
  const y = Math.min(...ys);
  return { x, y, w: Math.max(...xs) - x, h: Math.max(...ys) - y };
}

export function unionBounds(boxes: Box[]): Box | undefined {
  if (!boxes.length) return undefined;
  let x1 = Infinity;
  let y1 = Infinity;
  let x2 = -Infinity;
  let y2 = -Infinity;
  for (const b of boxes) {
    x1 = Math.min(x1, b.x);
    y1 = Math.min(y1, b.y);
    x2 = Math.max(x2, b.x + b.w);
    y2 = Math.max(y2, b.y + b.h);
  }
  return { x: x1, y: y1, w: x2 - x1, h: y2 - y1 };
}

export function intersects(a: Box, b: Box): boolean {
  return a.x < b.x + b.w && b.x < a.x + a.w && a.y < b.y + b.h && b.y < a.y + a.h;
}

/** Normalises a drag rectangle from two corner points. */
export function rectFromPoints(a: Point, b: Point): Box {
  return {
    x: Math.min(a.x, b.x),
    y: Math.min(a.y, b.y),
    w: Math.abs(a.x - b.x),
    h: Math.abs(a.y - b.y),
  };
}

/** Resize handle: n, s, e, w, ne, nw, se, sw. */
export type Handle = 'n' | 's' | 'e' | 'w' | 'ne' | 'nw' | 'se' | 'sw';

export const HANDLES: Handle[] = ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w'];

/** Handle position as fractions of the box (0..1). */
export function handleFraction(handle: Handle): Point {
  return {
    x: handle.includes('w') ? 0 : handle.includes('e') ? 1 : 0.5,
    y: handle.includes('n') ? 0 : handle.includes('s') ? 1 : 0.5,
  };
}

const MIN_SIZE = 1;

/**
 * Resizes a rotated box by dragging `handle` to `pointer` (slide coordinates). The opposite
 * handle stays fixed. With `keepAspect` the original width/height ratio is kept (corner
 * handles), and side handles scale the other axis around the centre line.
 */
export function resizeBox(
  box: RotatedBox,
  handle: Handle,
  pointer: Point,
  keepAspect = false,
): RotatedBox {
  const f = handleFraction(handle);
  const c = center(box);
  // Work in the box's unrotated frame.
  const local = rotatePoint(pointer, c, -box.rotation);
  const anchorLocal = { x: box.x + (1 - f.x) * box.w, y: box.y + (1 - f.y) * box.h };
  let w = box.w;
  let h = box.h;
  const sideX = f.x === 0.5 ? 0 : f.x === 0 ? -1 : 1;
  const sideY = f.y === 0.5 ? 0 : f.y === 0 ? -1 : 1;
  if (sideX) w = Math.max(MIN_SIZE, (local.x - anchorLocal.x) * sideX);
  if (sideY) h = Math.max(MIN_SIZE, (local.y - anchorLocal.y) * sideY);
  if (keepAspect && box.w > 0 && box.h > 0) {
    const ratio = box.w / box.h;
    if (sideX && sideY) {
      // Follow whichever axis moved further, proportionally.
      if (w / box.w > h / box.h) h = w / ratio;
      else w = h * ratio;
    } else if (sideX) h = w / ratio;
    else w = h * ratio;
  }
  // New box in local frame: anchored at the opposite handle (or centre line for sides).
  const lx = sideX ? (sideX > 0 ? anchorLocal.x : anchorLocal.x - w) : c.x - w / 2;
  const ly = sideY ? (sideY > 0 ? anchorLocal.y : anchorLocal.y - h) : c.y - h / 2;
  // The fixed point in world coordinates must not move: rotate the new centre around it.
  const fixedLocal = { x: anchorLocal.x, y: anchorLocal.y };
  if (!sideX) fixedLocal.x = c.x;
  if (!sideY) fixedLocal.y = c.y;
  const fixedWorld = rotatePoint(fixedLocal, c, box.rotation);
  const newCenterLocal = { x: lx + w / 2, y: ly + h / 2 };
  const offset = rotatePoint(
    { x: newCenterLocal.x - fixedLocal.x, y: newCenterLocal.y - fixedLocal.y },
    { x: 0, y: 0 },
    box.rotation,
  );
  const newCenter = { x: fixedWorld.x + offset.x, y: fixedWorld.y + offset.y };
  return { x: newCenter.x - w / 2, y: newCenter.y - h / 2, w, h, rotation: box.rotation };
}

/** Rotation (degrees, 0–360) that points the box's top at `pointer`; Shift snaps to 15°. */
export function rotationTowards(box: Box, pointer: Point, snap = false): number {
  const c = center(box);
  let deg = (Math.atan2(pointer.y - c.y, pointer.x - c.x) * 180) / Math.PI + 90;
  if (snap) deg = Math.round(deg / 15) * 15;
  deg = ((deg % 360) + 360) % 360;
  return Math.round(deg * 100) / 100;
}

/** True when `p` lies inside the rotated box. */
export function containsPoint(box: RotatedBox, p: Point, tolerance = 0): boolean {
  const local = rotatePoint(p, center(box), -box.rotation);
  return (
    local.x >= box.x - tolerance &&
    local.x <= box.x + box.w + tolerance &&
    local.y >= box.y - tolerance &&
    local.y <= box.y + box.h + tolerance
  );
}
