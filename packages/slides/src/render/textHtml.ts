import { textDefaults, type TextDefaults } from '../model/layouts';
import { resolveColor } from '../model/themes';
import type {
  AutoShape,
  BulletStyle,
  LayoutId,
  Paragraph,
  ParagraphAlign,
  TextBody,
  TextRun,
  Theme,
} from '../model/types';

/*
 * Text is rendered as HTML (inside SVG foreignObject on the canvas, and inside a
 * contenteditable while editing). Both use this one serializer so what you edit is what
 * you see, and `parseTextDom` maps an edited DOM back to the model.
 */

const escape = (s: string) =>
  s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

export function cssFont(font: string): string {
  return `'${font.replace(/'/g, '')}', 'Segoe UI', system-ui, sans-serif`;
}

export interface TextRenderContext {
  theme: Theme;
  shape: AutoShape | null;
  layout?: LayoutId;
}

function fontFor(ctx: TextRenderContext, d: TextDefaults): string {
  return d.font === 'major' ? ctx.theme.majorFont : ctx.theme.minorFont;
}

function runStyle(ctx: TextRenderContext, run: TextRun): string {
  const parts: string[] = [];
  if (run.bold !== undefined) parts.push(`font-weight:${run.bold ? 700 : 400}`);
  if (run.italic !== undefined) parts.push(`font-style:${run.italic ? 'italic' : 'normal'}`);
  const deco = [run.underline && 'underline', run.strike && 'line-through'].filter(Boolean);
  if (run.underline !== undefined || run.strike !== undefined) {
    parts.push(`text-decoration:${deco.length ? deco.join(' ') : 'none'}`);
  }
  if (run.size !== undefined) parts.push(`font-size:${run.size}px`);
  if (run.font) parts.push(`font-family:${cssFont(run.font)}`);
  if (run.color) parts.push(`color:${resolveColor(ctx.theme, run.color)}`);
  return parts.join(';');
}

/** Run attributes that round-trip theme colours (CSS only carries the resolved hex). */
function runAttrs(run: TextRun): string {
  let attrs = '';
  if (run.color && !run.color.startsWith('#')) attrs += ` data-color="${escape(run.color)}"`;
  if (run.font) attrs += ` data-font="${escape(run.font)}"`;
  return attrs;
}

export function effectiveBullet(p: Paragraph, d: TextDefaults): Exclude<BulletStyle, never> {
  return p.bullet ?? (d.bullet ? 'bullet' : 'none');
}

/** Inner HTML of a text body: one `<p>` per paragraph. */
export function textBodyHtml(ctx: TextRenderContext, body: TextBody | undefined): string {
  const paragraphs = body?.paragraphs.length ? body.paragraphs : [{ runs: [] }];
  return paragraphs
    .map((p) => {
      const level = p.level ?? 0;
      const d = textDefaults(ctx.shape, ctx.layout, level);
      const bullet = effectiveBullet(p, d);
      const firstSize = p.runs.find((r) => r.size !== undefined)?.size ?? d.size;
      const style = [
        `font-size:${firstSize}px`,
        level ? `padding-left:${level * 36}px` : '',
        p.align ? `text-align:${p.align}` : '',
      ]
        .filter(Boolean)
        .join(';');
      const runs = p.runs
        .filter((r) => r.text)
        .map((r) => {
          const text = escape(r.text).replace(/\n/g, '<br>');
          const s = runStyle(ctx, r);
          // A run with no direct formatting still gets a span so the size resets to the default.
          return `<span style="${s || `font-size:${d.size}px`}"${runAttrs(r)}${
            s ? '' : ' data-plain="1"'
          }>${text}</span>`;
        })
        .join('');
      return (
        `<p class="wd-sl-p wd-sl-b-${bullet}" data-level="${level}" data-b="${p.bullet ?? ''}"` +
        `${p.align ? ` data-align="${p.align}"` : ''} style="${style}">${runs || '<br>'}</p>`
      );
    })
    .join('');
}

/** Container style (default font, size, colour, alignment, anchoring) for a text body. */
export function textContainerStyle(
  ctx: TextRenderContext,
  body: TextBody | undefined,
): Record<string, string> {
  const d = textDefaults(ctx.shape, ctx.layout);
  const anchor = body?.anchor ?? d.anchor;
  return {
    fontFamily: cssFont(fontFor(ctx, d)),
    fontSize: `${d.size}px`,
    fontWeight: d.bold ? '700' : '400',
    color: resolveColor(ctx.theme, d.color),
    textAlign: d.align,
    justifyContent: anchor === 'top' ? 'flex-start' : anchor === 'bottom' ? 'flex-end' : 'center',
  };
}

// ---------------------------------------------------------------------------------------------
// DOM → model

interface InlineFormat {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  size?: number;
  font?: string;
  color?: string;
}

function rgbToHex(value: string): string | undefined {
  const v = value.trim();
  if (/^#[0-9a-f]{6}$/i.test(v)) return v.toUpperCase();
  if (/^#[0-9a-f]{3}$/i.test(v)) {
    return ('#' + [...v.slice(1)].map((c) => c + c).join('')).toUpperCase();
  }
  const m = /^rgba?\((\d+)[,\s]+(\d+)[,\s]+(\d+)/i.exec(v);
  if (!m) return undefined;
  return (
    '#' + [m[1], m[2], m[3]].map((n) => Number(n).toString(16).padStart(2, '0')).join('')
  ).toUpperCase();
}

function firstFamily(value: string): string | undefined {
  const first = value
    .split(',')[0]
    ?.trim()
    .replace(/^['"]|['"]$/g, '');
  return first || undefined;
}

function formatOf(el: HTMLElement, inherited: InlineFormat): InlineFormat {
  const f: InlineFormat = { ...inherited };
  const tag = el.tagName.toLowerCase();
  if (tag === 'b' || tag === 'strong') f.bold = true;
  if (tag === 'i' || tag === 'em') f.italic = true;
  if (tag === 'u') f.underline = true;
  if (tag === 's' || tag === 'strike' || tag === 'del') f.strike = true;
  if (tag === 'font') {
    const color = el.getAttribute('color');
    const face = el.getAttribute('face');
    if (color) f.color = rgbToHex(color) ?? color;
    if (face) f.font = firstFamily(face);
  }
  const st = el.style;
  if (st.fontWeight) f.bold = st.fontWeight === 'bold' || Number(st.fontWeight) >= 600;
  if (st.fontStyle) f.italic = st.fontStyle === 'italic';
  const deco = st.textDecorationLine || st.textDecoration;
  if (deco) {
    f.underline = deco.includes('underline');
    f.strike = deco.includes('line-through');
  }
  if (st.fontSize && !el.dataset.plain) {
    const px = parseFloat(st.fontSize);
    if (Number.isFinite(px)) f.size = px;
  } else if (el.dataset.plain) {
    delete f.size;
  }
  if (el.dataset.font) f.font = el.dataset.font;
  else if (st.fontFamily) f.font = firstFamily(st.fontFamily);
  if (el.dataset.color) f.color = el.dataset.color;
  else if (st.color) f.color = rgbToHex(st.color) ?? f.color;
  return f;
}

function pushText(runs: TextRun[], text: string, f: InlineFormat) {
  if (!text) return;
  const run: TextRun = { text };
  for (const [k, v] of Object.entries(f)) {
    if (v !== undefined) (run as unknown as Record<string, unknown>)[k] = v;
  }
  const last = runs.at(-1);
  if (last && sameFormat(last, run)) last.text += text;
  else runs.push(run);
}

function sameFormat(a: TextRun, b: TextRun): boolean {
  const keys: (keyof TextRun)[] = [
    'bold',
    'italic',
    'underline',
    'strike',
    'size',
    'font',
    'color',
  ];
  return keys.every((k) => a[k] === b[k]);
}

function collectRuns(node: Node, f: InlineFormat, runs: TextRun[]): void {
  if (node.nodeType === 3) {
    pushText(runs, (node.textContent ?? '').replace(/\u200b/g, ''), f);
    return;
  }
  if (node.nodeType !== 1) return;
  const el = node as HTMLElement;
  if (el.tagName === 'BR') {
    // A trailing <br> only keeps an empty line open.
    if (el.nextSibling) pushText(runs, '\n', f);
    return;
  }
  const next = formatOf(el, f);
  for (const c of el.childNodes) collectRuns(c, next, runs);
}

const BLOCKS = new Set(['P', 'DIV', 'LI', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6']);

/** Reads paragraphs back from an edited text container. */
export function parseTextDom(root: HTMLElement, previous?: TextBody): TextBody {
  const paragraphs: Paragraph[] = [];
  let loose: Node[] = [];
  const flushLoose = () => {
    if (!loose.length) return;
    const runs: TextRun[] = [];
    for (const n of loose) collectRuns(n, {}, runs);
    paragraphs.push({ runs });
    loose = [];
  };
  for (const node of root.childNodes) {
    if (node.nodeType === 1 && BLOCKS.has((node as HTMLElement).tagName)) {
      flushLoose();
      const el = node as HTMLElement;
      const runs: TextRun[] = [];
      for (const c of el.childNodes) collectRuns(c, {}, runs);
      const p: Paragraph = { runs };
      const level = Number(el.dataset.level ?? 0);
      if (level) p.level = level;
      const b = el.dataset.b;
      if (b === 'none' || b === 'bullet' || b === 'number') p.bullet = b;
      const align = (el.style.textAlign || el.getAttribute('align') || el.dataset.align) as
        ParagraphAlign | '';
      if (align === 'left' || align === 'center' || align === 'right' || align === 'justify') {
        p.align = align;
      } else if (align === ('start' as string)) p.align = 'left';
      paragraphs.push(p);
    } else {
      loose.push(node);
    }
  }
  flushLoose();
  if (!paragraphs.length) paragraphs.push({ runs: [] });
  const body: TextBody = { paragraphs };
  if (previous?.anchor) body.anchor = previous.anchor;
  return body;
}
