import {
  crc32,
  createDocument,
  el,
  findChild,
  getAttributeNS,
  inflateEntry,
  isZip,
  OoxmlError,
  parseXml,
  readZip,
  serializeXmlBytes,
  textContent,
  writeZip,
  type CoreProperties,
  type XmlElement,
  type ZipWriteEntry,
} from '@workdeck/formats-ooxml';

/** OpenDocument namespaces. */
export const ODF = {
  office: 'urn:oasis:names:tc:opendocument:xmlns:office:1.0',
  style: 'urn:oasis:names:tc:opendocument:xmlns:style:1.0',
  text: 'urn:oasis:names:tc:opendocument:xmlns:text:1.0',
  table: 'urn:oasis:names:tc:opendocument:xmlns:table:1.0',
  draw: 'urn:oasis:names:tc:opendocument:xmlns:drawing:1.0',
  fo: 'urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0',
  svg: 'urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0',
  number: 'urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0',
  presentation: 'urn:oasis:names:tc:opendocument:xmlns:presentation:1.0',
  meta: 'urn:oasis:names:tc:opendocument:xmlns:meta:1.0',
  manifest: 'urn:oasis:names:tc:opendocument:xmlns:manifest:1.0',
  of: 'urn:oasis:names:tc:opendocument:xmlns:of:1.2',
  xlink: 'http://www.w3.org/1999/xlink',
  dc: 'http://purl.org/dc/elements/1.1/',
} as const;

/** `xmlns:` declarations for every root Workdeck writes. */
export const ODF_XMLNS = Object.fromEntries(
  Object.entries(ODF).map(([prefix, uri]) => [`xmlns:${prefix}`, uri]),
);

export const MIMETYPES = {
  odt: 'application/vnd.oasis.opendocument.text',
  ods: 'application/vnd.oasis.opendocument.spreadsheet',
  odp: 'application/vnd.oasis.opendocument.presentation',
} as const;

/** An opened OpenDocument package. */
export interface OdfPackage {
  mimetype: string;
  /** `office:document-content`. */
  content: XmlElement;
  /** `office:document-styles`, when present. */
  styles?: XmlElement;
  meta?: XmlElement;
  /** Any other file by its path in the package, e.g. `Pictures/1.png`. */
  file(path: string): Uint8Array | undefined;
}

/** Opens an ODF zip and checks it is the expected kind. */
export function readOdfPackage(bytes: Uint8Array, expected: string): OdfPackage {
  if (!isZip(bytes)) throw new OoxmlError('not-a-package', 'This is not an OpenDocument file.');
  const entries = new Map(readZip(bytes).map((e) => [e.name, e]));
  const read = (name: string) => {
    const entry = entries.get(name);
    return entry ? inflateEntry(entry) : undefined;
  };
  const xml = (name: string) => {
    const data = read(name);
    return data ? parseXml(data).root : undefined;
  };
  const mimetype = new TextDecoder().decode(read('mimetype') ?? new Uint8Array()).trim();
  if (mimetype && mimetype !== expected && !mimetype.startsWith(`${expected}-`)) {
    throw new OoxmlError('wrong-format', `Expected ${expected}, found ${mimetype}.`);
  }
  const content = xml('content.xml');
  if (!content) throw new OoxmlError('invalid-package', 'The file has no content.xml.');
  return {
    mimetype: mimetype || expected,
    content,
    styles: xml('styles.xml'),
    meta: xml('meta.xml'),
    file: (path) => read(path.replace(/^\.?\//, '')),
  };
}

/** A file to put in a package besides content.xml, styles.xml and meta.xml. */
export interface OdfExtraFile {
  path: string;
  data: Uint8Array;
  mediaType: string;
}

/**
 * Builds an ODF package: `mimetype` first and uncompressed, as the spec requires, then the
 * XML parts and a manifest listing everything.
 */
export function writeOdfPackage(
  mimetype: string,
  parts: { content: XmlElement; styles: XmlElement; meta: XmlElement },
  extra: OdfExtraFile[] = [],
): Uint8Array {
  const type = new TextEncoder().encode(mimetype);
  const manifest = el(
    'manifest:manifest',
    { 'xmlns:manifest': ODF.manifest, 'manifest:version': '1.3' },
    el('manifest:file-entry', {
      'manifest:full-path': '/',
      'manifest:version': '1.3',
      'manifest:media-type': mimetype,
    }),
    ['content.xml', 'styles.xml', 'meta.xml'].map((path) =>
      el('manifest:file-entry', { 'manifest:full-path': path, 'manifest:media-type': 'text/xml' }),
    ),
    extra.map((f) =>
      el('manifest:file-entry', {
        'manifest:full-path': f.path,
        'manifest:media-type': f.mediaType,
      }),
    ),
  );
  const entries: ZipWriteEntry[] = [
    {
      name: 'mimetype',
      raw: {
        name: 'mimetype',
        method: 0,
        crc32: crc32(type),
        size: type.length,
        compressed: type,
        flags: 0,
        dosTime: 0,
        dosDate: 0x21,
        externalAttributes: 0,
        versionMadeBy: 20,
        comment: '',
      },
    },
    { name: 'content.xml', data: serializeXmlBytes(createDocument(parts.content)) },
    { name: 'styles.xml', data: serializeXmlBytes(createDocument(parts.styles)) },
    { name: 'meta.xml', data: serializeXmlBytes(createDocument(parts.meta)) },
    ...extra.map((f) => ({ name: f.path, data: f.data })),
    { name: 'META-INF/manifest.xml', data: serializeXmlBytes(createDocument(manifest)) },
  ];
  return writeZip(entries);
}

const UNITS: Record<string, number> = {
  pt: 1,
  in: 72,
  cm: 72 / 2.54,
  mm: 72 / 25.4,
  pc: 12,
  px: 0.75,
};

/** An ODF length such as `2.54cm` or `12pt` in points; undefined when unreadable. */
export function toPt(length: string | undefined): number | undefined {
  const m = /^(-?\d*\.?\d+)(pt|in|cm|mm|pc|px)?$/.exec(length?.trim() ?? '');
  if (!m) return undefined;
  return Number(m[1]) * UNITS[m[2] ?? 'pt']!;
}

/** Points as an ODF length in centimetres. */
export const cm = (pt: number) => `${Math.round((pt * 2.54 * 1000) / 72) / 1000}cm`;

/** `#RRGGBB` (any case) as upper-case hex without `#`; undefined for `transparent` and junk. */
export function hexColor(value: string | undefined): string | undefined {
  const m = /^#([0-9a-f]{6})$/i.exec(value?.trim() ?? '');
  return m ? m[1]!.toUpperCase() : undefined;
}

/** Title, author and dates from meta.xml. */
export function readMeta(meta: XmlElement | undefined): CoreProperties {
  const root = meta && findChild(meta, ODF.office, 'meta');
  if (!root) return {};
  const out: CoreProperties = {};
  const text = (ns: string, local: string) => {
    const node = findChild(root, ns, local);
    return node ? textContent(node) : undefined;
  };
  const fields: [keyof CoreProperties, string | undefined][] = [
    ['title', text(ODF.dc, 'title')],
    ['subject', text(ODF.dc, 'subject')],
    ['description', text(ODF.dc, 'description')],
    ['creator', text(ODF.meta, 'initial-creator') ?? text(ODF.dc, 'creator')],
    ['lastModifiedBy', text(ODF.dc, 'creator')],
    ['created', text(ODF.meta, 'creation-date')],
    ['modified', text(ODF.dc, 'date')],
  ];
  for (const [key, value] of fields) if (value) out[key] = value;
  return out;
}

/** meta.xml for core properties; `modified` is stamped now. */
export function metaXml(props: CoreProperties, now = new Date()): XmlElement {
  const iso = now.toISOString().replace(/\.\d+Z$/, 'Z');
  return el(
    'office:document-meta',
    { ...ODF_XMLNS, 'office:version': '1.3' },
    el(
      'office:meta',
      {},
      el('meta:generator', {}, 'Workdeck'),
      props.title && el('dc:title', {}, props.title),
      props.subject && el('dc:subject', {}, props.subject),
      props.description && el('dc:description', {}, props.description),
      props.creator && el('meta:initial-creator', {}, props.creator),
      (props.lastModifiedBy ?? props.creator) &&
        el('dc:creator', {}, props.lastModifiedBy ?? props.creator!),
      el('meta:creation-date', {}, props.created ?? iso),
      el('dc:date', {}, iso),
    ),
  );
}

/** An attribute in a namespace, by local name. */
export const attr = (node: XmlElement | undefined, ns: string, local: string) =>
  node ? getAttributeNS(node, ns, local) : undefined;
