import type { ReactNode } from 'react';
import { niceTicks, type ChartData } from '../model/chart';
import type { ChartType } from '../model/sheet';

/** Workdeck's own default series palette. */
export const SERIES_COLORS = [
  '#4F46E5',
  '#D97706',
  '#0F766E',
  '#BE185D',
  '#2563EB',
  '#65A30D',
  '#7C3AED',
  '#475569',
];

function fmt(n: number): string {
  const a = Math.abs(n);
  if (a >= 1e9) return `${+(n / 1e9).toFixed(1)}B`;
  if (a >= 1e6) return `${+(n / 1e6).toFixed(1)}M`;
  if (a >= 1e4) return `${+(n / 1e3).toFixed(1)}K`;
  return String(+n.toPrecision(6));
}

export interface ChartViewProps {
  type: ChartType;
  data: ChartData;
  width: number;
  height: number;
  title?: string;
}

/** Renders a chart as SVG: column, bar, line, area, scatter and pie. */
export function ChartView({ type, data, width, height, title }: ChartViewProps) {
  const series = data.series.filter((s) => s.values.some((v) => v !== null));
  const titleH = title ? 28 : 10;
  const legendH = series.length > 0 ? 24 : 0;
  const plot = {
    x: 48,
    y: titleH + 4,
    w: Math.max(10, width - 64),
    h: Math.max(10, height - titleH - legendH - 34),
  };
  let body: ReactNode = null;

  if (type === 'pie') {
    const s = series[0];
    const values = (s?.values ?? []).map((v) => Math.max(0, v ?? 0));
    const total = values.reduce((a, b) => a + b, 0);
    const r = Math.max(5, Math.min(plot.w, plot.h + 20) / 2 - 4);
    const cx = width / 2;
    const cy = titleH + 4 + r;
    let angle = -Math.PI / 2;
    body = (
      <g>
        {values.map((v, i) => {
          if (!total || !v) return null;
          const a = (v / total) * Math.PI * 2;
          const x1 = cx + r * Math.cos(angle);
          const y1 = cy + r * Math.sin(angle);
          angle += a;
          const x2 = cx + r * Math.cos(angle);
          const y2 = cy + r * Math.sin(angle);
          const large = a > Math.PI ? 1 : 0;
          const d =
            values.filter(Boolean).length === 1
              ? `M ${cx - r} ${cy} a ${r} ${r} 0 1 0 ${2 * r} 0 a ${r} ${r} 0 1 0 ${-2 * r} 0`
              : `M ${cx} ${cy} L ${x1} ${y1} A ${r} ${r} 0 ${large} 1 ${x2} ${y2} Z`;
          return (
            <path
              key={i}
              d={d}
              fill={SERIES_COLORS[i % SERIES_COLORS.length]}
              stroke="#fff"
              strokeWidth={1}
            />
          );
        })}
      </g>
    );
    return (
      <svg
        className="ws-chart-svg"
        width={width}
        height={height}
        role="img"
        aria-label={title ?? 'Pie chart'}
      >
        <rect width={width} height={height} fill="#fff" />
        {title && (
          <text x={width / 2} y={20} textAnchor="middle" className="ws-chart-title">
            {title}
          </text>
        )}
        {body}
        <Legend
          items={data.categories.map((c, i) => ({
            name: c,
            color: SERIES_COLORS[i % SERIES_COLORS.length]!,
          }))}
          width={width}
          y={height - 14}
        />
      </svg>
    );
  }

  const all = series.flatMap((s) => s.values.filter((v): v is number => v !== null));
  const min = Math.min(0, ...all);
  const max = Math.max(0, ...all, all.length ? -Infinity : 1);
  const ticks = niceTicks(min, max);
  const lo = ticks[0]!;
  const hi = ticks[ticks.length - 1]!;
  const horizontal = type === 'bar';
  const n = Math.max(1, data.categories.length);
  const valuePos = (v: number) =>
    horizontal
      ? plot.x + ((v - lo) / (hi - lo || 1)) * plot.w
      : plot.y + plot.h - ((v - lo) / (hi - lo || 1)) * plot.h;

  let xTicks: number[] | undefined;
  let xLo = 0;
  let xHi = 1;
  if (type === 'scatter') {
    const xs = series.flatMap((s) => (s.xs ?? []).filter((v): v is number => v !== null));
    xTicks = niceTicks(Math.min(...xs, 0), Math.max(...xs, 1));
    xLo = xTicks[0]!;
    xHi = xTicks[xTicks.length - 1]!;
  }
  const xPos = (x: number) => plot.x + ((x - xLo) / (xHi - xLo || 1)) * plot.w;
  const band = (horizontal ? plot.h : plot.w) / n;
  const catPos = (i: number) => (horizontal ? plot.y + band * i : plot.x + band * i);

  const grid = ticks.map((t) => {
    const p = valuePos(t);
    return horizontal ? (
      <g key={t}>
        <line x1={p} x2={p} y1={plot.y} y2={plot.y + plot.h} className="ws-chart-grid" />
        <text x={p} y={plot.y + plot.h + 14} textAnchor="middle" className="ws-chart-tick">
          {fmt(t)}
        </text>
      </g>
    ) : (
      <g key={t}>
        <line x1={plot.x} x2={plot.x + plot.w} y1={p} y2={p} className="ws-chart-grid" />
        <text x={plot.x - 6} y={p + 4} textAnchor="end" className="ws-chart-tick">
          {fmt(t)}
        </text>
      </g>
    );
  });

  const maxLabels = Math.max(1, Math.floor((horizontal ? plot.h : plot.w) / 40));
  const every = Math.ceil(n / maxLabels);
  const cats =
    type === 'scatter'
      ? xTicks!.map((t) => (
          <text
            key={t}
            x={xPos(t)}
            y={plot.y + plot.h + 14}
            textAnchor="middle"
            className="ws-chart-tick"
          >
            {fmt(t)}
          </text>
        ))
      : data.categories.map((c, i) =>
          i % every ? null : horizontal ? (
            <text
              key={i}
              x={plot.x - 6}
              y={catPos(i) + band / 2 + 4}
              textAnchor="end"
              className="ws-chart-tick"
            >
              {c.length > 10 ? c.slice(0, 9) + '…' : c}
            </text>
          ) : (
            <text
              key={i}
              x={catPos(i) + band / 2}
              y={plot.y + plot.h + 14}
              textAnchor="middle"
              className="ws-chart-tick"
            >
              {c.length > 12 ? c.slice(0, 11) + '…' : c}
            </text>
          ),
        );

  const zero = valuePos(Math.max(lo, Math.min(hi, 0)));
  if (type === 'column' || type === 'bar') {
    const groupW = band * 0.7;
    const barW = groupW / Math.max(1, series.length);
    body = series.map((s, si) =>
      s.values.map((v, i) => {
        if (v === null) return null;
        const p = valuePos(v);
        const off = catPos(i) + (band - groupW) / 2 + barW * si;
        return horizontal ? (
          <rect
            key={`${si}-${i}`}
            x={Math.min(p, zero)}
            y={off}
            width={Math.abs(p - zero)}
            height={Math.max(1, barW - 1)}
            fill={SERIES_COLORS[si % SERIES_COLORS.length]}
          />
        ) : (
          <rect
            key={`${si}-${i}`}
            x={off}
            y={Math.min(p, zero)}
            width={Math.max(1, barW - 1)}
            height={Math.abs(p - zero)}
            fill={SERIES_COLORS[si % SERIES_COLORS.length]}
          />
        );
      }),
    );
  } else if (type === 'line' || type === 'area') {
    body = series.map((s, si) => {
      const pts = s.values.map((v, i) =>
        v === null ? null : ([catPos(i) + band / 2, valuePos(v)] as const),
      );
      const valid = pts.filter((p): p is readonly [number, number] => p !== null);
      const color = SERIES_COLORS[si % SERIES_COLORS.length]!;
      const line = valid.map((p, i) => `${i ? 'L' : 'M'} ${p[0]} ${p[1]}`).join(' ');
      if (type === 'area' && valid.length) {
        const area = `${line} L ${valid[valid.length - 1]![0]} ${zero} L ${valid[0]![0]} ${zero} Z`;
        return <path key={si} d={area} fill={color} fillOpacity={0.55} stroke={color} />;
      }
      return (
        <g key={si}>
          <path d={line} fill="none" stroke={color} strokeWidth={2} />
          {valid.map((p, i) => (
            <circle key={i} cx={p[0]} cy={p[1]} r={2.5} fill={color} />
          ))}
        </g>
      );
    });
  } else if (type === 'scatter') {
    body = series.map((s, si) =>
      s.values.map((v, i) => {
        const x = s.xs?.[i];
        if (v === null || x === null || x === undefined) return null;
        return (
          <circle
            key={`${si}-${i}`}
            cx={xPos(x)}
            cy={valuePos(v)}
            r={3.5}
            fill={SERIES_COLORS[si % SERIES_COLORS.length]}
          />
        );
      }),
    );
  }

  return (
    <svg
      className="ws-chart-svg"
      width={width}
      height={height}
      role="img"
      aria-label={title ?? `${type} chart`}
    >
      <rect width={width} height={height} fill="#fff" />
      {title && (
        <text x={width / 2} y={20} textAnchor="middle" className="ws-chart-title">
          {title}
        </text>
      )}
      {grid}
      <line
        x1={plot.x}
        x2={horizontal ? plot.x : plot.x + plot.w}
        y1={horizontal ? plot.y : plot.y + plot.h}
        y2={plot.y + plot.h}
        className="ws-chart-axis"
      />
      {body}
      {cats}
      <Legend
        items={series.map((s, i) => ({
          name: s.name,
          color: SERIES_COLORS[i % SERIES_COLORS.length]!,
        }))}
        width={width}
        y={height - 12}
      />
    </svg>
  );
}

function Legend({
  items,
  width,
  y,
}: {
  items: { name: string; color: string }[];
  width: number;
  y: number;
}) {
  const shown = items.slice(0, 8);
  const itemW = Math.min(110, width / Math.max(1, shown.length));
  const start = (width - itemW * shown.length) / 2;
  return (
    <g className="ws-chart-legend">
      {shown.map((it, i) => (
        <g key={i} transform={`translate(${start + i * itemW}, ${y - 8})`}>
          <rect width={9} height={9} fill={it.color} />
          <text x={13} y={8.5} className="ws-chart-tick">
            {it.name.length > 14 ? it.name.slice(0, 13) + '…' : it.name}
          </text>
        </g>
      ))}
    </g>
  );
}
