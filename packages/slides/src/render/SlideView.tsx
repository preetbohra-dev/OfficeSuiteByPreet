import { memo, useId, type CSSProperties, type ReactNode } from 'react';
import type { MediaStore } from '../model/store';
import { resolveColor, tint } from '../model/themes';
import type {
  AutoShape,
  ColorValue,
  Fill,
  Presentation,
  Shape,
  Slide,
  TableShape,
  Theme,
} from '../model/types';
import { isTextEmpty } from '../model/ops';
import { designLayout, placeholdersFor } from '../model/layouts';
import { geometryPath, isLinear } from './paths';
import { textBodyHtml, textContainerStyle, type TextRenderContext } from './textHtml';

export interface SlideViewProps {
  slide: Slide;
  deck: Presentation;
  media: MediaStore;
  /** Show "Click to add title" prompts in empty placeholders (editor only). */
  prompts?: boolean;
  /** Shape whose text is hidden because it is being edited in place. */
  editingId?: string;
  /** Shapes to hide entirely (slide show animation state). */
  hidden?: ReadonlySet<string>;
  className?: string;
  style?: CSSProperties;
  /** Accessible name; thumbnails pass e.g. "Slide 3". */
  label?: string;
}

/** Inset between a text box edge and its text (PowerPoint's 0.1" / 0.05" defaults). */
export const TEXT_INSET = { x: 7.2, y: 3.6 };

function textBlock(
  key: string,
  ctx: TextRenderContext,
  shape: AutoShape,
  prompt: string | undefined,
  hide: boolean,
): ReactNode {
  const body = shape.text;
  const showPrompt = prompt && isTextEmpty(body);
  if (hide || (!showPrompt && isTextEmpty(body))) return null;
  const style = textContainerStyle(ctx, body);
  const html = showPrompt
    ? `<p class="wd-sl-p wd-sl-b-none wd-sl-prompt">${prompt}</p>`
    : textBodyHtml(ctx, body);
  return (
    <foreignObject key={key} x={0} y={0} width={shape.w} height={shape.h} className="wd-sl-fo">
      <div
        className="wd-sl-text"
        style={{
          ...style,
          width: shape.w,
          height: shape.h,
          padding: `${TEXT_INSET.y}px ${TEXT_INSET.x}px`,
        }}
        dangerouslySetInnerHTML={{ __html: html }}
      />
    </foreignObject>
  );
}

function tableBlock(theme: Theme, table: TableShape): ReactNode {
  const accent = resolveColor(theme, 'accent1');
  return (
    <foreignObject x={0} y={0} width={table.w} height={table.h} className="wd-sl-fo">
      <table className="wd-sl-table" style={{ width: table.w, height: table.h }}>
        <colgroup>
          {table.columns.map((w, i) => (
            <col key={i} style={{ width: w }} />
          ))}
        </colgroup>
        <tbody>
          {table.rows.map((row, r) => (
            <tr key={r} style={{ height: row.height }}>
              {row.cells.map((cell, c) => {
                const header = r === 0;
                const cellColor = cell.fill && solidOf(cell.fill);
                const background = cellColor
                  ? resolveColor(theme, cellColor)
                  : cell.fill?.type === 'none'
                    ? 'transparent'
                    : header
                      ? accent
                      : r % 2
                        ? tint(accent, 0.18)
                        : tint(accent, 0.32);
                const ctx: TextRenderContext = { theme, shape: null };
                return (
                  <td
                    key={c}
                    style={{
                      background,
                      color: header ? resolveColor(theme, 'lt1') : resolveColor(theme, 'tx1'),
                      fontWeight: header ? 700 : 400,
                      fontFamily: textContainerStyle(ctx, cell.text).fontFamily,
                    }}
                    data-cell={`${r}:${c}`}
                    dangerouslySetInnerHTML={{ __html: textBodyHtml(ctx, cell.text) }}
                  />
                );
              })}
            </tr>
          ))}
        </tbody>
      </table>
    </foreignObject>
  );
}

/** An SVG paint for a fill: a colour, or `url(#id)` with the gradient to put in `<defs>`. */
export function paint(
  theme: Theme,
  fill: Fill | ColorValue,
  id: string,
): { value: string; def?: ReactNode } {
  if (typeof fill === 'string') return { value: resolveColor(theme, fill) };
  if (fill.type === 'none') return { value: 'none' };
  if (fill.type === 'solid') return { value: resolveColor(theme, fill.color) };
  const stops = fill.stops.map((s, i) => (
    <stop key={i} offset={s.position} stopColor={resolveColor(theme, s.color)} />
  ));
  if (fill.radial) {
    return {
      value: `url(#${id})`,
      def: (
        <radialGradient id={id} cx="50%" cy="50%" r="71%">
          {stops}
        </radialGradient>
      ),
    };
  }
  const a = (fill.angle * Math.PI) / 180;
  const dx = Math.round(Math.cos(a) * 5000) / 10000;
  const dy = Math.round(Math.sin(a) * 5000) / 10000;
  return {
    value: `url(#${id})`,
    def: (
      <linearGradient id={id} x1={0.5 - dx} y1={0.5 - dy} x2={0.5 + dx} y2={0.5 + dy}>
        {stops}
      </linearGradient>
    ),
  };
}

/** Solid colour standing in for a fill where gradients are not drawn (table cells). */
function solidOf(fill: Fill): ColorValue | undefined {
  return fill.type === 'solid'
    ? fill.color
    : fill.type === 'gradient'
      ? fill.stops[0]?.color
      : undefined;
}

interface ShapeProps {
  shape: Shape;
  deck: Presentation;
  slide: Slide;
  media: MediaStore;
  prompts: boolean;
  editingId?: string;
  hidden?: ReadonlySet<string>;
  markerId: string;
}

function ShapeView({
  shape,
  deck,
  slide,
  media,
  prompts,
  editingId,
  hidden,
  markerId,
}: ShapeProps) {
  if (hidden?.has(shape.id)) return null;
  const theme = deck.theme;
  const cx = shape.x + shape.w / 2;
  const cy = shape.y + shape.h / 2;
  const transform =
    `${shape.rotation ? `rotate(${shape.rotation} ${cx} ${cy}) ` : ''}` +
    `translate(${shape.x} ${shape.y})`;
  const flip =
    shape.flipH || shape.flipV
      ? `translate(${shape.flipH ? shape.w : 0} ${shape.flipV ? shape.h : 0}) scale(${shape.flipH ? -1 : 1} ${shape.flipV ? -1 : 1})`
      : undefined;
  const common = { 'data-shape-id': shape.id, transform };

  switch (shape.type) {
    case 'group':
      return (
        <g data-shape-id={shape.id}>
          {shape.children.map((c) => (
            <ShapeView
              key={c.id}
              shape={c}
              deck={deck}
              slide={slide}
              media={media}
              prompts={prompts}
              editingId={editingId}
              hidden={hidden}
              markerId={markerId}
            />
          ))}
        </g>
      );
    case 'image': {
      const href = media.url(shape.mediaId);
      return (
        <g {...common}>
          <g transform={flip}>
            {href ? (
              <image
                href={href}
                width={shape.w}
                height={shape.h}
                preserveAspectRatio="none"
                aria-label={shape.description}
              />
            ) : (
              <rect width={shape.w} height={shape.h} fill="#ddd" />
            )}
          </g>
        </g>
      );
    }
    case 'table':
      return <g {...common}>{tableBlock(theme, shape)}</g>;
    case 'preserved':
      return (
        <g {...common}>
          <rect
            width={shape.w}
            height={shape.h}
            fill="rgba(128,128,128,0.08)"
            stroke="#8a8a8a"
            strokeDasharray="6 4"
          />
          <text
            x={shape.w / 2}
            y={shape.h / 2}
            textAnchor="middle"
            dominantBaseline="middle"
            fontSize={Math.max(10, Math.min(18, shape.h / 6))}
            fill="#6b6b6b"
          >
            {shape.label} (kept from the file)
          </text>
        </g>
      );
    case 'shape': {
      const linear = isLinear(shape.geometry);
      const painted = linear
        ? { value: 'none' }
        : paint(theme, shape.fill, `${markerId}-${shape.id}-f`);
      const fill = painted.value;
      const stroke = shape.outline.color ? resolveColor(theme, shape.outline.color) : 'none';
      const d = geometryPath(shape.geometry, shape.w, shape.h, shape.adjust);
      const promptSpec =
        prompts && shape.placeholder
          ? placeholdersFor(deck, slide).find(
              (p) => p.role === shape.placeholder!.role && p.idx === shape.placeholder!.idx,
            )
          : undefined;
      const prompt =
        prompts && shape.placeholder ? (promptSpec?.prompt ?? 'Click to add text') : undefined;
      const drawPath = fill !== 'none' || stroke !== 'none';
      return (
        <g {...common}>
          {painted.def && <defs>{painted.def}</defs>}
          <g transform={flip}>
            {drawPath && (
              <path
                d={d}
                fill={fill}
                stroke={stroke}
                strokeWidth={shape.outline.width}
                strokeDasharray={
                  shape.outline.dash
                    ? `${shape.outline.width * 3} ${shape.outline.width * 2}`
                    : undefined
                }
                markerStart={shape.outline.headEnd ? `url(#${markerId}-${shape.id}-s)` : undefined}
                markerEnd={shape.outline.tailEnd ? `url(#${markerId}-${shape.id}-e)` : undefined}
              />
            )}
            {(shape.outline.headEnd || shape.outline.tailEnd) && (
              <defs>
                {(['s', 'e'] as const).map((end) => (
                  <marker
                    key={end}
                    id={`${markerId}-${shape.id}-${end}`}
                    viewBox="0 0 10 10"
                    refX={end === 'e' ? 8 : 2}
                    refY={5}
                    markerWidth={5}
                    markerHeight={5}
                    orient="auto-start-reverse"
                  >
                    <path d="M0 0L10 5L0 10Z" fill={stroke} />
                  </marker>
                ))}
              </defs>
            )}
          </g>
          {prompts && shape.placeholder && isTextEmpty(shape.text) && editingId !== shape.id && (
            <rect
              className="wd-sl-ph-outline"
              width={shape.w}
              height={shape.h}
              fill="none"
              stroke="#9a9a9a"
              strokeDasharray="4 3"
              vectorEffect="non-scaling-stroke"
            />
          )}
          {textBlock(
            'text',
            { theme, shape, layout: slide.layout },
            shape,
            prompt,
            editingId === shape.id,
          )}
        </g>
      );
    }
  }
}

/** Renders one slide as SVG in slide units (points); it scales to its container. */
export const SlideView = memo(function SlideView({
  slide,
  deck,
  media,
  prompts = false,
  editingId,
  hidden,
  className,
  style,
  label,
}: SlideViewProps) {
  const markerId = useId().replace(/[^a-zA-Z0-9_-]/g, '');
  const { width, height } = deck.size;
  const design = designLayout(deck, slide);
  const background = paint(
    deck.theme,
    slide.background ?? design?.background ?? 'bg1',
    `${markerId}-bg`,
  );
  return (
    <svg
      className={className ? `wd-sl-slide ${className}` : 'wd-sl-slide'}
      viewBox={`0 0 ${width} ${height}`}
      preserveAspectRatio="xMidYMid meet"
      style={style}
      role="img"
      aria-label={label}
    >
      {background.def && <defs>{background.def}</defs>}
      <rect width={width} height={height} fill={background.value} />
      {design && (
        <g className="wd-sl-design" pointerEvents="none">
          {design.shapes.map((shape) => (
            <ShapeView
              key={shape.id}
              shape={shape}
              deck={deck}
              slide={slide}
              media={media}
              prompts={false}
              markerId={markerId}
            />
          ))}
        </g>
      )}
      {slide.shapes.map((shape) => (
        // Wrapper without a transform attribute, so the slide show can animate it with CSS.
        <g key={shape.id} data-anim={shape.id}>
          <ShapeView
            shape={shape}
            deck={deck}
            slide={slide}
            media={media}
            prompts={prompts}
            editingId={editingId}
            hidden={hidden}
            markerId={markerId}
          />
        </g>
      ))}
    </svg>
  );
});
