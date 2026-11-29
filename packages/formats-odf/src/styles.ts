import {
  childElements,
  findChild,
  isElement,
  localName,
  type ParagraphProperties,
  type RunProperties,
  type XmlElement,
} from '@workdeck/formats-ooxml';
import { attr, hexColor, ODF, toPt, type OdfPackage } from './package';

export interface OdfStyle {
  name: string;
  family: string;
  parent?: string;
  /** From a common (named) style rather than an automatic one. */
  common: boolean;
  element: XmlElement;
}

/**
 * Every style of a package: common styles, automatic styles of styles.xml (used by headers and
 * master pages) and of content.xml (used by the body), with parent chains and font names.
 */
export class OdfStyles {
  private readonly common = new Map<string, OdfStyle>();
  private readonly content = new Map<string, OdfStyle>();
  private readonly stylesAuto = new Map<string, OdfStyle>();
  private readonly defaults = new Map<string, XmlElement>();
  private readonly fonts = new Map<string, string>();
  readonly lists = new Map<string, XmlElement>();
  readonly pageLayouts = new Map<string, XmlElement>();
  readonly dataStyles = new Map<string, XmlElement>();
  /** `draw:gradient` definitions by name (presentations and drawings). */
  readonly gradients = new Map<string, XmlElement>();
  readonly masterPages: XmlElement[] = [];

  constructor(pkg: OdfPackage) {
    const section = (root: XmlElement | undefined, local: string) =>
      root ? findChild(root, ODF.office, local) : undefined;
    this.collect(section(pkg.styles, 'styles'), this.common, true);
    this.collect(section(pkg.styles, 'automatic-styles'), this.stylesAuto, false);
    this.collect(section(pkg.content, 'automatic-styles'), this.content, false);
    for (const root of [pkg.styles, pkg.content]) {
      const decls = section(root, 'font-face-decls');
      for (const face of decls ? childElements(decls) : []) {
        const name = attr(face, ODF.style, 'name');
        const family = attr(face, ODF.svg, 'font-family');
        if (name && family) this.fonts.set(name, family.replace(/^['"]|['"]$/g, ''));
      }
    }
    const master = section(pkg.styles, 'master-styles');
    for (const page of master ? childElements(master) : []) {
      if (isElement(page, ODF.style, 'master-page')) this.masterPages.push(page);
    }
  }

  private collect(root: XmlElement | undefined, into: Map<string, OdfStyle>, common: boolean) {
    for (const node of root ? childElements(root) : []) {
      const local = localName(node.name);
      const name = attr(node, ODF.style, 'name');
      if (local === 'gradient') {
        const gradientName = attr(node, ODF.draw, 'name');
        if (gradientName) this.gradients.set(gradientName, node);
      } else if (local === 'default-style') {
        const family = attr(node, ODF.style, 'family');
        if (family) this.defaults.set(family, node);
      } else if (local === 'style' && name) {
        const family = attr(node, ODF.style, 'family') ?? '';
        const parent = attr(node, ODF.style, 'parent-style-name');
        into.set(`${family}:${name}`, {
          name,
          family,
          common,
          element: node,
          ...(parent ? { parent } : {}),
        });
      } else if (local === 'list-style' && name) {
        this.lists.set(name, node);
      } else if (local === 'page-layout' && name) {
        this.pageLayouts.set(name, node);
      } else if (name && node.name.startsWith('number:') && local.endsWith('-style')) {
        this.dataStyles.set(name, node);
      }
    }
  }

  /** A style by family and name; body references look in content.xml first. */
  get(family: string, name: string | undefined, inStyles = false): OdfStyle | undefined {
    if (!name) return undefined;
    const key = `${family}:${name}`;
    return (inStyles ? this.stylesAuto : this.content).get(key) ?? this.common.get(key);
  }

  /** The style and its ancestors, nearest first (cycles cut). */
  chain(family: string, name: string | undefined, inStyles = false): OdfStyle[] {
    const out: OdfStyle[] = [];
    const seen = new Set<string>();
    for (let s = this.get(family, name, inStyles); s && !seen.has(s.name);) {
      seen.add(s.name);
      out.push(s);
      s = s.parent ? this.common.get(`${family}:${s.parent}`) : undefined;
    }
    return out;
  }

  /** `<style:*-properties>` of the family default, then each ancestor, then the style itself. */
  properties(
    family: string,
    name: string | undefined,
    local: string,
    inStyles = false,
    withDefault = true,
  ) {
    const chain = this.chain(family, name, inStyles).reverse();
    const out: XmlElement[] = [];
    const def = withDefault ? this.defaults.get(family) : undefined;
    const fromDefault = def && findChild(def, ODF.style, local);
    if (fromDefault) out.push(fromDefault);
    for (const s of chain) {
      const p = findChild(s.element, ODF.style, local);
      if (p) out.push(p);
    }
    return out;
  }

  fontFamily(name: string | undefined): string | undefined {
    return name ? (this.fonts.get(name) ?? name) : undefined;
  }
}

/** Run formatting from `style:text-properties` elements, later ones winning. */
export function runProperties(styles: OdfStyles, props: XmlElement[]): RunProperties {
  const out: RunProperties = {};
  for (const p of props) {
    const weight = attr(p, ODF.fo, 'font-weight');
    if (weight) out.bold = weight === 'bold' || Number(weight) >= 600;
    const style = attr(p, ODF.fo, 'font-style');
    if (style) out.italic = style === 'italic' || style === 'oblique';
    const under = attr(p, ODF.style, 'text-underline-style');
    if (under) {
      out.underline =
        under === 'none'
          ? 'none'
          : attr(p, ODF.style, 'text-underline-type') === 'double'
            ? 'double'
            : 'single';
    }
    const strike = attr(p, ODF.style, 'text-line-through-style');
    if (strike) out.strike = strike !== 'none';
    const size = toPt(attr(p, ODF.fo, 'font-size'));
    if (size) out.fontSize = size;
    const font =
      styles.fontFamily(attr(p, ODF.style, 'font-name')) ?? attr(p, ODF.fo, 'font-family');
    if (font) out.font = font.replace(/^['"]|['"]$/g, '');
    const color = hexColor(attr(p, ODF.fo, 'color'));
    if (color) out.color = color;
    const position = attr(p, ODF.style, 'text-position');
    if (position) {
      const first = position.split(/\s+/)[0]!;
      if (first === 'super' || parseFloat(first) > 0) out.vertAlign = 'superscript';
      else if (first === 'sub' || parseFloat(first) < 0) out.vertAlign = 'subscript';
      else delete out.vertAlign;
    }
    const background = hexColor(attr(p, ODF.fo, 'background-color'));
    if (background) out.shading = background;
  }
  // Explicit "off" values only matter against a parent; leave them out of the result.
  if (out.bold === false) delete out.bold;
  if (out.italic === false) delete out.italic;
  if (out.strike === false) delete out.strike;
  if (out.underline === 'none') delete out.underline;
  return out;
}

const ALIGN: Record<string, ParagraphProperties['align']> = {
  start: 'left',
  left: 'left',
  center: 'center',
  end: 'right',
  right: 'right',
  justify: 'justify',
};

/** Paragraph formatting from `style:paragraph-properties` elements, later ones winning. */
export function paragraphProperties(props: XmlElement[]): ParagraphProperties {
  const out: ParagraphProperties = {};
  for (const p of props) {
    const align = ALIGN[attr(p, ODF.fo, 'text-align') ?? ''];
    if (align) out.align = align;
    const left = toPt(attr(p, ODF.fo, 'margin-left'));
    if (left !== undefined) out.indentLeft = left;
    const right = toPt(attr(p, ODF.fo, 'margin-right'));
    if (right !== undefined) out.indentRight = right;
    const indent = toPt(attr(p, ODF.fo, 'text-indent'));
    if (indent !== undefined) {
      delete out.firstLine;
      delete out.hanging;
      if (indent > 0) out.firstLine = indent;
      else if (indent < 0) out.hanging = -indent;
    }
    const before = toPt(attr(p, ODF.fo, 'margin-top'));
    if (before !== undefined) out.spaceBefore = before;
    const after = toPt(attr(p, ODF.fo, 'margin-bottom'));
    if (after !== undefined) out.spaceAfter = after;
    const height = attr(p, ODF.fo, 'line-height');
    if (height?.endsWith('%')) out.lineSpacing = { rule: 'auto', value: parseFloat(height) / 100 };
    else if (toPt(height)) out.lineSpacing = { rule: 'exact', value: toPt(height)! };
    const least = toPt(attr(p, ODF.style, 'line-height-at-least'));
    if (least) out.lineSpacing = { rule: 'atLeast', value: least };
    if (attr(p, ODF.fo, 'break-before') === 'page') out.pageBreakBefore = true;
    if (attr(p, ODF.fo, 'keep-with-next') === 'always') out.keepNext = true;
  }
  return out;
}
