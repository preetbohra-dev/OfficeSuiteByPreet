import { CT, NS, PKG_NS, REL } from './namespaces';
import type { OpcPackage } from './opc';
import { createDocument, el, findChild, textContent, type XmlDocument } from './xml';

/** Document metadata from docProps/core.xml. Dates are ISO 8601 strings as stored. */
export interface CoreProperties {
  title?: string;
  subject?: string;
  creator?: string;
  keywords?: string;
  description?: string;
  lastModifiedBy?: string;
  revision?: string;
  created?: string;
  modified?: string;
}

const FIELDS: [keyof CoreProperties, string, string][] = [
  ['title', PKG_NS.dc, 'title'],
  ['subject', PKG_NS.dc, 'subject'],
  ['creator', PKG_NS.dc, 'creator'],
  ['keywords', PKG_NS.coreProperties, 'keywords'],
  ['description', PKG_NS.dc, 'description'],
  ['lastModifiedBy', PKG_NS.coreProperties, 'lastModifiedBy'],
  ['revision', PKG_NS.coreProperties, 'revision'],
  ['created', PKG_NS.dcterms, 'created'],
  ['modified', PKG_NS.dcterms, 'modified'],
];

/** Reads core properties, found through the package relationship (or the usual location). */
export function readCoreProperties(pkg: OpcPackage): CoreProperties {
  const part =
    pkg.findRelatedPart('/', REL.coreProperties) ??
    (pkg.hasPart('/docProps/core.xml') ? '/docProps/core.xml' : undefined);
  if (!part || !pkg.hasPart(part)) return {};
  const root = pkg.readXml(part).root;
  const out: CoreProperties = {};
  for (const [key, ns, local] of FIELDS) {
    const node = findChild(root, ns, local);
    if (node) out[key] = textContent(node);
  }
  return out;
}

/** Builds a docProps/core.xml document. */
export function buildCoreProperties(props: CoreProperties): XmlDocument {
  const prefixes: Record<string, string> = {
    [PKG_NS.dc]: 'dc',
    [PKG_NS.dcterms]: 'dcterms',
    [PKG_NS.coreProperties]: 'cp',
  };
  const children = FIELDS.filter(([key]) => props[key] !== undefined).map(([key, ns, local]) => {
    const isDate = key === 'created' || key === 'modified';
    return el(
      `${prefixes[ns]}:${local}`,
      isDate ? { 'xsi:type': 'dcterms:W3CDTF' } : {},
      props[key]!,
    );
  });
  return createDocument(
    el(
      'cp:coreProperties',
      {
        'xmlns:cp': PKG_NS.coreProperties,
        'xmlns:dc': PKG_NS.dc,
        'xmlns:dcterms': PKG_NS.dcterms,
        'xmlns:dcmitype': PKG_NS.dcmitype,
        'xmlns:xsi': PKG_NS.xsi,
      },
      children,
    ),
  );
}

/** W3CDTF timestamp without milliseconds, as Office writes it. */
export function w3cdtf(date: Date): string {
  return date.toISOString().replace(/\.\d{3}Z$/, 'Z');
}

/** Adds docProps/core.xml and docProps/app.xml plus their package relationships. */
export function addDocProps(
  pkg: OpcPackage,
  props: CoreProperties,
  application = 'Workdeck',
): void {
  const now = w3cdtf(new Date());
  pkg.writeXml(
    '/docProps/core.xml',
    buildCoreProperties({ created: now, modified: now, ...props }),
    CT.coreProperties,
  );
  pkg.addRelationship('/', REL.coreProperties, '/docProps/core.xml');
  pkg.writeXml(
    '/docProps/app.xml',
    createDocument(
      el(
        'Properties',
        { xmlns: NS.extendedProperties, 'xmlns:vt': NS.docPropsVTypes },
        el('Application', {}, application),
      ),
    ),
    CT.extendedProperties,
  );
  pkg.addRelationship('/', REL.extendedProperties, '/docProps/app.xml');
}
