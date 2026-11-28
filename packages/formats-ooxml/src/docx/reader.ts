import { readCoreProperties } from '../core-properties';
import { openDocument } from '../detect';
import { ANY_NS, REL } from '../namespaces';
import type { OpcPackage } from '../opc';
import {
  findChild,
  getAttributeNS,
  inNamespace,
  isElement,
  localName,
  textContent,
  type XmlElement,
} from '../xml';
import type {
  DocxBlock,
  DocxDocument,
  DocxParagraph,
  DocxRun,
  DocxTable,
  DocxTableCell,
  RunContent,
  RunProperties,
} from './model';

const W = ANY_NS.w;

interface StyleInfo {
  name?: string;
  basedOn?: string;
  outlineLevel?: number;
}

const val = (el: XmlElement | undefined) => (el ? getAttributeNS(el, W, 'val') : undefined);

/** ST_OnOff: a toggle element is on unless its val says otherwise. */
function onOff(el: XmlElement | undefined): boolean | undefined {
  if (!el) return undefined;
  const v = val(el);
  return v === undefined || !/^(0|false|off)$/i.test(v);
}

function readStyles(pkg: OpcPackage, mainPart: string): Map<string, StyleInfo> {
  const styles = new Map<string, StyleInfo>();
  const part = pkg.findRelatedPart(mainPart, REL.styles);
  if (!part || !pkg.hasPart(part)) return styles;
  for (const style of pkg.readXml(part).root.children) {
    if (!isElement(style, W, 'style')) continue;
    const id = getAttributeNS(style, W, 'styleId');
    if (id === undefined) continue;
    const info: StyleInfo = {};
    const name = val(findChild(style, W, 'name'));
    const basedOn = val(findChild(style, W, 'basedOn'));
    const pPr = findChild(style, W, 'pPr');
    const outline = pPr && val(findChild(pPr, W, 'outlineLvl'));
    if (name !== undefined) info.name = name;
    if (basedOn !== undefined) info.basedOn = basedOn;
    if (outline !== undefined) info.outlineLevel = Number(outline);
    styles.set(id, info);
  }
  return styles;
}

function headingLevel(
  styleId: string | undefined,
  directOutline: string | undefined,
  styles: Map<string, StyleInfo>,
): number | undefined {
  if (directOutline !== undefined) {
    const n = Number(directOutline);
    return n >= 0 && n < 9 ? n + 1 : undefined;
  }
  const seen = new Set<string>();
  for (let id = styleId; id !== undefined && !seen.has(id); id = styles.get(id)?.basedOn) {
    seen.add(id);
    const style = styles.get(id);
    const byName = /^heading ([1-9])$/i.exec(style?.name ?? '');
    if (byName) return Number(byName[1]);
    if (!style && /^Heading[1-9]$/.test(id)) return Number(id.slice(7));
    if (style?.outlineLevel !== undefined && style.outlineLevel < 9) return style.outlineLevel + 1;
  }
  return undefined;
}

function readRunProperties(rPr: XmlElement | undefined): RunProperties {
  const props: RunProperties = {};
  if (!rPr) return props;
  const bold = onOff(findChild(rPr, W, 'b'));
  const italic = onOff(findChild(rPr, W, 'i'));
  const u = findChild(rPr, W, 'u');
  const sz = val(findChild(rPr, W, 'sz'));
  const fonts = findChild(rPr, W, 'rFonts');
  const font = fonts && (getAttributeNS(fonts, W, 'ascii') ?? getAttributeNS(fonts, W, 'hAnsi'));
  const color = val(findChild(rPr, W, 'color'));
  if (bold !== undefined) props.bold = bold;
  if (italic !== undefined) props.italic = italic;
  if (u) props.underline = val(u) ?? 'single';
  if (sz !== undefined && Number.isFinite(Number(sz))) props.fontSize = Number(sz) / 2;
  if (font !== undefined) props.font = font;
  if (color !== undefined) props.color = color;
  return props;
}

function readRun(r: XmlElement): DocxRun {
  const content: RunContent[] = [];
  const pushText = (text: string) => {
    const last = content.at(-1);
    if (last?.type === 'text') last.text += text;
    else content.push({ type: 'text', text });
  };
  for (const c of r.children) {
    if (!inNamespace(c, W)) continue;
    switch (localName(c.name)) {
      case 't':
        pushText(textContent(c));
        break;
      case 'tab':
      case 'ptab':
        content.push({ type: 'tab' });
        break;
      case 'br': {
        const kind = getAttributeNS(c, W, 'type');
        content.push({
          type: 'break',
          kind: kind === 'page' ? 'page' : kind === 'column' ? 'column' : 'line',
        });
        break;
      }
      case 'cr':
        content.push({ type: 'break', kind: 'line' });
        break;
      case 'noBreakHyphen':
        pushText('‑');
        break;
      case 'softHyphen':
        pushText('­');
        break;
    }
  }
  return { properties: readRunProperties(findChild(r, W, 'rPr')), content };
}

/** Elements whose children are runs that belong to the surrounding paragraph. */
const RUN_CONTAINERS = new Set([
  'hyperlink',
  'ins',
  'moveTo',
  'smartTag',
  'fldSimple',
  'customXml',
  'dir',
  'bdo',
]);

function collectRuns(parent: XmlElement, out: DocxRun[]): void {
  for (const c of parent.children) {
    if (!inNamespace(c, W)) continue;
    const local = localName(c.name);
    if (local === 'r') out.push(readRun(c));
    else if (RUN_CONTAINERS.has(local)) collectRuns(c, out);
    else if (local === 'sdt') {
      const content = findChild(c, W, 'sdtContent');
      if (content) collectRuns(content, out);
    }
  }
}

function readParagraph(p: XmlElement, styles: Map<string, StyleInfo>): DocxParagraph {
  const pPr = findChild(p, W, 'pPr');
  const styleId = pPr && val(findChild(pPr, W, 'pStyle'));
  const outline = pPr && val(findChild(pPr, W, 'outlineLvl'));
  const runs: DocxRun[] = [];
  collectRuns(p, runs);
  const para: DocxParagraph = { type: 'paragraph', runs };
  if (styleId !== undefined) para.styleId = styleId;
  const level = headingLevel(styleId, outline, styles);
  if (level !== undefined) para.headingLevel = level;
  return para;
}

function readTable(tbl: XmlElement, styles: Map<string, StyleInfo>): DocxTable {
  const table: DocxTable = { type: 'table', rows: [] };
  for (const tr of tbl.children) {
    if (!isElement(tr, W, 'tr')) continue;
    const cells: DocxTableCell[] = [];
    for (const tc of tr.children) {
      if (!isElement(tc, W, 'tc')) continue;
      const cell: DocxTableCell = { blocks: readBlocks(tc, styles) };
      const tcPr = findChild(tc, W, 'tcPr');
      const span = tcPr && val(findChild(tcPr, W, 'gridSpan'));
      const vMerge = tcPr && findChild(tcPr, W, 'vMerge');
      if (span !== undefined && Number(span) > 1) cell.gridSpan = Number(span);
      if (vMerge) cell.vMerge = val(vMerge) === 'restart' ? 'restart' : 'continue';
      cells.push(cell);
    }
    table.rows.push({ cells });
  }
  return table;
}

function readBlocks(parent: XmlElement, styles: Map<string, StyleInfo>): DocxBlock[] {
  const blocks: DocxBlock[] = [];
  for (const c of parent.children) {
    if (!inNamespace(c, W)) continue;
    const local = localName(c.name);
    if (local === 'p') blocks.push(readParagraph(c, styles));
    else if (local === 'tbl') blocks.push(readTable(c, styles));
    else if (local === 'sdt') {
      const content = findChild(c, W, 'sdtContent');
      if (content) blocks.push(...readBlocks(content, styles));
    } else if (local === 'customXml') blocks.push(...readBlocks(c, styles));
  }
  return blocks;
}

/** Reads the body of a .docx (or .docm/.dotx/.dotm) into paragraphs and tables. */
export function readDocx(input: Uint8Array | OpcPackage): DocxDocument {
  const { pkg, info } = openDocument(input, 'wordprocessing');
  const styles = readStyles(pkg, info.mainPart);
  const body = findChild(pkg.readXml(info.mainPart).root, W, 'body');
  return {
    blocks: body ? readBlocks(body, styles) : [],
    coreProperties: readCoreProperties(pkg),
  };
}
