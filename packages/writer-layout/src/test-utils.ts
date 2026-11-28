import { LayoutEngine } from './engine';
import type { Layout, LineFragment, Page } from './layout';
import { MonospaceMeasurer } from './measure';
import type { Block, LayoutDocument, Section } from './model';

/**
 * Test fixtures. With the default 10pt font of the monospace fake, every
 * character is 6pt wide and every single-spaced line 10pt tall. The small
 * test page has a 180×180 body: 30 characters per line, 18 lines per page.
 */
export const measurer = new MonospaceMeasurer();

export const SMALL_PAGE: Section['page'] = {
  width: 200,
  height: 200,
  margins: { top: 10, bottom: 10, left: 10, right: 10 },
  headerDistance: 5,
  footerDistance: 5,
};

export function section(blocks: Block[], extra: Partial<Section> = {}): Section {
  return { page: SMALL_PAGE, ...extra, blocks };
}

export function doc(blocks: Block[], extra: Partial<Section> = {}): LayoutDocument {
  return { defaultFont: { family: 'Mono', size: 10 }, sections: [section(blocks, extra)] };
}

export function multiDoc(sections: Section[]): LayoutDocument {
  return { defaultFont: { family: 'Mono', size: 10 }, sections };
}

export const engine = (): LayoutEngine => new LayoutEngine({ measurer });

export const run = (d: LayoutDocument): Layout => engine().layout(d);

export const bodyLines = (page: Page | undefined): LineFragment[] =>
  (page?.fragments ?? []).filter((f): f is LineFragment => f.kind === 'line');

export const lineText = (line: LineFragment): string => line.runs.map((r) => r.text).join('');

/** Text of every body line per page, trailing spaces trimmed. */
export const pageTexts = (layout: Layout): string[][] =>
  layout.pages.map((p) => bodyLines(p).map((l) => lineText(l).trimEnd()));

/** A paragraph of `lines` full lines of 30 characters (29 letters + space). */
export function filler(lines: number, tag = 'x'): string {
  const word = tag.repeat(29);
  return Array.from({ length: lines }, () => word).join(' ');
}

/** Deterministic pseudo-random generator for fuzz-style tests. */
export function rng(seed: number): () => number {
  let s = seed >>> 0;
  return () => {
    s = (s * 1664525 + 1013904223) >>> 0;
    return s / 0x100000000;
  };
}
