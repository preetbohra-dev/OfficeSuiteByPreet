import { readCoreProperties } from '../core-properties';
import { openDocument } from '../detect';
import { ANY_NS, PKG_NS } from '../namespaces';
import type { OpcPackage } from '../opc';
import {
  findChild,
  getAttribute,
  getAttributeNS,
  isElement,
  textContent,
  type XmlElement,
} from '../xml';
import type { PptxPresentation, PptxShape, PptxSlide } from './model';

const P = ANY_NS.p;
const A = ANY_NS.a;
const MC = PKG_NS.markupCompatibility;

function paragraphText(p: XmlElement): string {
  let out = '';
  for (const c of p.children) {
    if (isElement(c, A, 'r') || isElement(c, A, 'fld')) {
      const t = findChild(c, A, 't');
      if (t) out += textContent(t);
    } else if (isElement(c, A, 'br')) {
      out += '\n';
    }
  }
  return out;
}

function readShape(sp: XmlElement): PptxShape | undefined {
  const txBody = findChild(sp, P, 'txBody');
  if (!txBody) return undefined;
  const nv = findChild(sp, P, 'nvSpPr');
  const cNvPr = nv && findChild(nv, P, 'cNvPr');
  const nvPr = nv && findChild(nv, P, 'nvPr');
  const ph = nvPr && findChild(nvPr, P, 'ph');
  const paragraphs: string[] = [];
  for (const p of txBody.children) if (isElement(p, A, 'p')) paragraphs.push(paragraphText(p));
  const shape: PptxShape = {
    name: (cNvPr && getAttribute(cNvPr, 'name')) ?? '',
    paragraphs,
    text: paragraphs.join('\n'),
  };
  const id = cNvPr && getAttribute(cNvPr, 'id');
  if (id !== undefined) shape.id = Number(id);
  if (ph) {
    shape.placeholder = { type: getAttribute(ph, 'type') ?? 'obj' };
    const idx = getAttribute(ph, 'idx');
    if (idx !== undefined) shape.placeholder.idx = Number(idx);
  }
  return shape;
}

function collectShapes(tree: XmlElement, out: PptxShape[]): void {
  for (const c of tree.children) {
    if (c.type !== 'element') continue;
    if (isElement(c, P, 'sp')) {
      const shape = readShape(c);
      if (shape) out.push(shape);
    } else if (isElement(c, P, 'grpSp')) {
      collectShapes(c, out);
    } else if (isElement(c, MC, 'AlternateContent')) {
      // Fallback content only uses markup every consumer understands.
      const branch = findChild(c, MC, 'Fallback') ?? findChild(c, MC, 'Choice');
      if (branch) collectShapes(branch, out);
    }
  }
}

/** Reads slides (in order) and the text of each slide's shapes from a .pptx (or variant). */
export function readPptx(input: Uint8Array | OpcPackage): PptxPresentation {
  const { pkg, info } = openDocument(input, 'presentation');
  const presentation = pkg.readXml(info.mainPart).root;
  const slides: PptxSlide[] = [];
  const list = findChild(presentation, P, 'sldIdLst');
  for (const sldId of list ? list.children : []) {
    if (!isElement(sldId, P, 'sldId')) continue;
    const relId = getAttributeNS(sldId, ANY_NS.r, 'id');
    const rel = relId === undefined ? undefined : pkg.getRelationship(info.mainPart, relId);
    if (!rel?.targetPart || !pkg.hasPart(rel.targetPart)) continue;
    const root = pkg.readXml(rel.targetPart).root;
    const shapes: PptxShape[] = [];
    const cSld = findChild(root, P, 'cSld');
    const tree = cSld && findChild(cSld, P, 'spTree');
    if (tree) collectShapes(tree, shapes);
    const show = getAttribute(root, 'show');
    slides.push({ partName: rel.targetPart, hidden: show === '0' || show === 'false', shapes });
  }
  const result: PptxPresentation = { slides, coreProperties: readCoreProperties(pkg) };
  const size = findChild(presentation, P, 'sldSz');
  if (size) {
    result.slideSize = {
      cx: Number(getAttribute(size, 'cx')),
      cy: Number(getAttribute(size, 'cy')),
    };
  }
  return result;
}
