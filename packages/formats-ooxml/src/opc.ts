import { OoxmlError } from './errors';
import { CT, PKG_NS, isRelType } from './namespaces';
import { assertZipContainer } from './sniff';
import {
  createDocument,
  el,
  getAttribute,
  parseXml,
  serializeXmlBytes,
  type XmlDocument,
  type XmlElement,
} from './xml';
import { inflateEntry, readZip, writeZip, type ZipEntry, type ZipWriteEntry } from './zip';

const CONTENT_TYPES_NAME = '[Content_Types].xml';

export type TargetMode = 'Internal' | 'External';

export interface Relationship {
  id: string;
  type: string;
  /** Target exactly as written in the .rels part. */
  target: string;
  targetMode: TargetMode;
  /** Absolute part name the target resolves to (internal relationships only). */
  targetPart?: string;
}

export interface PartInfo {
  /** Absolute part name, e.g. `/word/document.xml`. */
  name: string;
  contentType: string | undefined;
}

interface Entry {
  /** ZIP entry name (part name without the leading slash). */
  name: string;
  raw?: ZipEntry;
  data?: Uint8Array;
  dirty: boolean;
}

/** Normalizes a part name: forward slashes, leading slash, `.` and `..` segments resolved. */
export function normalizePartName(name: string): string {
  const segments: string[] = [];
  for (const seg of name.replace(/\\/g, '/').split('/')) {
    if (seg === '' || seg === '.') continue;
    if (seg === '..') segments.pop();
    else segments.push(seg);
  }
  return '/' + segments.join('/');
}

/** The .rels part holding relationships of `source` (`/` for the package itself). */
export function relsPartName(source: string): string {
  const name = normalizePartName(source);
  if (name === '/') return '/_rels/.rels';
  const slash = name.lastIndexOf('/');
  return `${name.slice(0, slash)}/_rels/${name.slice(slash + 1)}.rels`;
}

/**
 * Resolves a relationship target against its source part (`/` for package relationships).
 * Absolute targets are taken as-is; relative ones are resolved against the source's folder.
 */
export function resolveRelationshipTarget(source: string, target: string): string {
  const clean = target.replace(/\\/g, '/').replace(/#.*$/, '');
  if (clean.startsWith('/')) return normalizePartName(clean);
  const src = normalizePartName(source);
  const base = src === '/' ? '/' : src.slice(0, src.lastIndexOf('/') + 1);
  return normalizePartName(base + clean);
}

/** Relative target from `source` to `partName`, as written into a .rels part. */
export function relativeTarget(source: string, partName: string): string {
  const from = normalizePartName(source);
  const fromDir = from === '/' ? [] : from.split('/').slice(1, -1);
  const to = normalizePartName(partName).split('/').slice(1);
  let common = 0;
  while (common < fromDir.length && common < to.length - 1 && fromDir[common] === to[common]) {
    common++;
  }
  return [...fromDir.slice(common).map(() => '..'), ...to.slice(common)].join('/');
}

function keyOf(name: string): string {
  return normalizePartName(name).slice(1).toLowerCase();
}

function extensionOf(name: string): string {
  const last = name.slice(name.lastIndexOf('/') + 1);
  const dot = last.lastIndexOf('.');
  return dot < 0 ? '' : last.slice(dot + 1).toLowerCase();
}

function safeDecode(value: string): string {
  try {
    return decodeURIComponent(value);
  } catch {
    return value;
  }
}

const encoder = new TextEncoder();

/**
 * An Open Packaging Conventions package (the ZIP container behind .docx/.xlsx/.pptx).
 *
 * Everything is preserved: parts that are not written keep their original compressed bytes, ZIP
 * entry order is kept, and the content-types and .rels parts are only re-serialized when changed.
 */
export class OpcPackage {
  private readonly entries: Entry[] = [];
  private readonly index = new Map<string, Entry>();
  private contentTypes!: XmlDocument;
  private readonly relsCache = new Map<string, XmlDocument>();

  private constructor() {}

  /** Opens a package from bytes. Throws typed errors for encrypted and legacy binary files. */
  static open(bytes: Uint8Array): OpcPackage {
    assertZipContainer(bytes);
    const pkg = new OpcPackage();
    for (const raw of readZip(bytes)) {
      const key = raw.name.toLowerCase();
      if (pkg.index.has(key)) continue;
      const entry: Entry = { name: raw.name, raw, dirty: false };
      pkg.entries.push(entry);
      pkg.index.set(key, entry);
    }
    const ct = pkg.index.get(CONTENT_TYPES_NAME.toLowerCase());
    if (!ct) {
      throw new OoxmlError('invalid-package', 'Not an OOXML package: [Content_Types].xml missing.');
    }
    pkg.contentTypes = parseXml(pkg.entryData(ct));
    return pkg;
  }

  /** Creates an empty package with default content types for `.rels` and `.xml`. */
  static create(): OpcPackage {
    const pkg = new OpcPackage();
    pkg.contentTypes = createDocument(
      el(
        'Types',
        { xmlns: PKG_NS.contentTypes },
        el('Default', { Extension: 'rels', ContentType: CT.relationships }),
        el('Default', { Extension: 'xml', ContentType: CT.xml }),
      ),
    );
    pkg.flushContentTypes();
    return pkg;
  }

  /** Absolute names of all parts, in ZIP order (excluding `[Content_Types].xml`). */
  get partNames(): string[] {
    return this.entries.filter((e) => this.isPart(e)).map((e) => '/' + e.name);
  }

  /** All parts with their content types. */
  listParts(): PartInfo[] {
    return this.partNames.map((name) => ({ name, contentType: this.getContentType(name) }));
  }

  hasPart(name: string): boolean {
    return this.findEntry(name) !== undefined;
  }

  /** True once a part has been written or created since opening. */
  isModified(name: string): boolean {
    return this.findEntry(name)?.dirty ?? false;
  }

  /** Content type from an Override, else from the Default for the part's extension. */
  getContentType(name: string): string | undefined {
    const key = keyOf(name);
    let fallback: string | undefined;
    for (const node of this.contentTypes.root.children) {
      if (node.type !== 'element') continue;
      const local = node.name.slice(node.name.indexOf(':') + 1);
      if (local === 'Override') {
        const partName = getAttribute(node, 'PartName');
        if (partName !== undefined && keyOf(safeDecode(partName)) === key) {
          return getAttribute(node, 'ContentType');
        }
      } else if (local === 'Default' && fallback === undefined) {
        if (getAttribute(node, 'Extension')?.toLowerCase() === extensionOf(key)) {
          fallback = getAttribute(node, 'ContentType');
        }
      }
    }
    return fallback;
  }

  /** Raw bytes of a part. Throws if the part does not exist. */
  readPart(name: string): Uint8Array {
    const entry = this.findEntry(name);
    if (!entry) throw new OoxmlError('invalid-package', `Part ${name} not found.`);
    return this.entryData(entry);
  }

  /** Parses a part as XML. */
  readXml(name: string): XmlDocument {
    return parseXml(this.readPart(name));
  }

  /**
   * Writes (or creates) a part. New parts need a content type unless their extension already has a
   * Default; passing one for an existing part changes it.
   */
  writePart(name: string, data: Uint8Array | string, contentType?: string): void {
    const partName = normalizePartName(name);
    if (partName === '/' || keyOf(partName) === CONTENT_TYPES_NAME.toLowerCase()) {
      throw new OoxmlError('invalid-package', `Invalid part name ${name}.`);
    }
    const bytes = typeof data === 'string' ? encoder.encode(data) : data;
    if (contentType !== undefined) this.setContentType(partName, contentType);
    else if (this.getContentType(partName) === undefined) {
      throw new OoxmlError('invalid-package', `Part ${partName} needs a content type.`);
    }
    this.relsCache.delete(keyOf(partName));
    this.setEntryData(partName, bytes);
  }

  /** Serializes and writes an XML part. */
  writeXml(name: string, doc: XmlDocument, contentType?: string): void {
    this.writePart(name, serializeXmlBytes(doc), contentType);
  }

  /**
   * Removes a part, its relationships part and its content-type override. Relationships pointing
   * at the part from elsewhere are left for the caller to remove.
   */
  removePart(name: string): boolean {
    const entry = this.findEntry(name);
    if (!entry) return false;
    this.removeEntry(entry);
    const rels = this.findEntry(relsPartName(name));
    if (rels) this.removeEntry(rels);
    this.relsCache.delete(keyOf(relsPartName(name)));
    this.removeOverride(name);
    return true;
  }

  /** Relationships whose source is `source` (`/` for package-level relationships). */
  getRelationships(source = '/'): Relationship[] {
    const doc = this.relsDoc(source, false);
    if (!doc) return [];
    const out: Relationship[] = [];
    for (const node of doc.root.children) {
      if (node.type !== 'element' || !node.name.endsWith('Relationship')) continue;
      const id = getAttribute(node, 'Id');
      const type = getAttribute(node, 'Type');
      const target = getAttribute(node, 'Target');
      if (id === undefined || type === undefined || target === undefined) continue;
      const targetMode: TargetMode =
        getAttribute(node, 'TargetMode') === 'External' ? 'External' : 'Internal';
      const rel: Relationship = { id, type, target, targetMode };
      if (targetMode === 'Internal') rel.targetPart = this.resolveTarget(source, target);
      out.push(rel);
    }
    return out;
  }

  /** Relationships of a given type (transitional or strict spelling). */
  getRelationshipsByType(source: string, type: string): Relationship[] {
    return this.getRelationships(source).filter((r) => isRelType(r.type, type));
  }

  /** Relationship by id. */
  getRelationship(source: string, id: string): Relationship | undefined {
    return this.getRelationships(source).find((r) => r.id === id);
  }

  /** Target part of the first internal relationship of `type` from `source`. */
  findRelatedPart(source: string, type: string): string | undefined {
    return this.getRelationshipsByType(source, type).find((r) => r.targetPart)?.targetPart;
  }

  /**
   * Resolves a target to an absolute part name. When the literal name does not exist but its
   * percent-decoded form does, the existing part's name is returned.
   */
  resolveTarget(source: string, target: string): string {
    const resolved = resolveRelationshipTarget(source, target);
    if (this.findEntry(resolved)) return '/' + this.findEntry(resolved)!.name;
    const decoded = resolveRelationshipTarget(source, safeDecode(target));
    const entry = this.findEntry(decoded);
    return entry ? '/' + entry.name : resolved;
  }

  /**
   * Adds a relationship. Internal targets may be given as absolute part names; they are written
   * relative to the source. Returns the new relationship.
   */
  addRelationship(
    source: string,
    type: string,
    target: string,
    options: { external?: boolean; id?: string } = {},
  ): Relationship {
    const doc = this.relsDoc(source, true)!;
    const existing = new Set(this.getRelationships(source).map((r) => r.id));
    let id = options.id;
    if (id === undefined) {
      let n = existing.size + 1;
      while (existing.has(`rId${n}`)) n++;
      id = `rId${n}`;
    } else if (existing.has(id)) {
      throw new OoxmlError('invalid-package', `Relationship id ${id} already exists.`);
    }
    const written =
      options.external || !target.startsWith('/') ? target : relativeTarget(source, target);
    const attrs: Record<string, string> = { Id: id, Type: type, Target: written };
    if (options.external) attrs.TargetMode = 'External';
    doc.root.children.push(el('Relationship', attrs));
    this.flushRels(source, doc);
    const rel: Relationship = {
      id,
      type,
      target: written,
      targetMode: options.external ? 'External' : 'Internal',
    };
    if (!options.external) rel.targetPart = this.resolveTarget(source, written);
    return rel;
  }

  /** Removes a relationship by id. Returns false if it did not exist. */
  removeRelationship(source: string, id: string): boolean {
    const doc = this.relsDoc(source, false);
    if (!doc) return false;
    const before = doc.root.children.length;
    doc.root.children = doc.root.children.filter(
      (n) => !(n.type === 'element' && getAttribute(n, 'Id') === id),
    );
    if (doc.root.children.length === before) return false;
    this.flushRels(source, doc);
    return true;
  }

  /** Writes the package to ZIP bytes. Untouched entries are copied byte-for-byte. */
  save(): Uint8Array {
    const out: ZipWriteEntry[] = this.entries.map((e) =>
      e.dirty || !e.raw
        ? { name: e.name, data: e.data ?? new Uint8Array() }
        : { name: e.name, raw: e.raw },
    );
    return writeZip(out);
  }

  private isPart(entry: Entry): boolean {
    return (
      !entry.name.endsWith('/') && entry.name.toLowerCase() !== CONTENT_TYPES_NAME.toLowerCase()
    );
  }

  private findEntry(name: string): Entry | undefined {
    const entry = this.index.get(keyOf(name));
    return entry && this.isPart(entry) ? entry : undefined;
  }

  private entryData(entry: Entry): Uint8Array {
    if (!entry.data) entry.data = entry.raw ? inflateEntry(entry.raw) : new Uint8Array();
    return entry.data;
  }

  private setEntryData(partName: string, data: Uint8Array): void {
    const key = keyOf(partName);
    let entry = this.index.get(key);
    if (!entry) {
      entry = { name: normalizePartName(partName).slice(1), dirty: true };
      this.entries.push(entry);
      this.index.set(key, entry);
    }
    entry.data = data;
    entry.dirty = true;
  }

  private removeEntry(entry: Entry): void {
    this.entries.splice(this.entries.indexOf(entry), 1);
    this.index.delete(entry.name.toLowerCase());
  }

  private flushContentTypes(): void {
    this.setEntryData('/' + CONTENT_TYPES_NAME, serializeXmlBytes(this.contentTypes));
  }

  private overrides(): XmlElement[] {
    return this.contentTypes.root.children.filter(
      (n): n is XmlElement => n.type === 'element' && n.name.endsWith('Override'),
    );
  }

  private setContentType(partName: string, contentType: string): void {
    if (this.getContentType(partName) === contentType) return;
    const key = keyOf(partName);
    const override = this.overrides().find(
      (o) => keyOf(safeDecode(getAttribute(o, 'PartName') ?? '')) === key,
    );
    if (override) {
      for (const a of override.attributes) if (a.name === 'ContentType') a.value = contentType;
    } else if (extensionOf(partName) === 'rels' && contentType === CT.relationships) {
      this.contentTypes.root.children.push(
        el('Default', { Extension: 'rels', ContentType: CT.relationships }),
      );
    } else {
      this.contentTypes.root.children.push(
        el('Override', { PartName: normalizePartName(partName), ContentType: contentType }),
      );
    }
    this.flushContentTypes();
  }

  private removeOverride(partName: string): void {
    const key = keyOf(partName);
    const root = this.contentTypes.root;
    const before = root.children.length;
    root.children = root.children.filter(
      (n) =>
        !(
          n.type === 'element' &&
          n.name.endsWith('Override') &&
          keyOf(safeDecode(getAttribute(n, 'PartName') ?? '')) === key
        ),
    );
    if (root.children.length !== before) this.flushContentTypes();
  }

  private relsDoc(source: string, create: boolean): XmlDocument | undefined {
    const relsName = relsPartName(source);
    const key = keyOf(relsName);
    const cached = this.relsCache.get(key);
    if (cached) return cached;
    let doc: XmlDocument | undefined;
    if (this.findEntry(relsName)) {
      doc = this.readXml(relsName);
    } else if (create) {
      doc = createDocument(el('Relationships', { xmlns: PKG_NS.relationships }));
    }
    if (doc) this.relsCache.set(key, doc);
    return doc;
  }

  private flushRels(source: string, doc: XmlDocument): void {
    const relsName = relsPartName(source);
    if (this.getContentType(relsName) !== CT.relationships) {
      this.setContentType(relsName, CT.relationships);
    }
    this.setEntryData(relsName, serializeXmlBytes(doc));
    this.relsCache.set(keyOf(relsName), doc);
  }
}
