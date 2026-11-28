import { XmlParseError } from './errors';

/** Namespace bound to the `xml` prefix. */
export const XML_NS = 'http://www.w3.org/XML/1998/namespace';
/** Namespace of `xmlns` / `xmlns:*` declaration attributes. */
export const XMLNS_NS = 'http://www.w3.org/2000/xmlns/';

export interface XmlAttribute {
  /** Qualified name exactly as written, e.g. `w:val` or `xmlns:w`. */
  name: string;
  /** Decoded value. */
  value: string;
  /** Resolved namespace URI, filled in by the parser for prefixed attributes. */
  namespace?: string;
}

export interface XmlElement {
  type: 'element';
  /** Qualified name exactly as written, e.g. `w:p`. */
  name: string;
  /** Attributes (including namespace declarations) in document order. */
  attributes: XmlAttribute[];
  children: XmlNode[];
  /** Resolved namespace URI, filled in by the parser. */
  namespace?: string;
}

export interface XmlText {
  type: 'text';
  value: string;
}

export interface XmlCData {
  type: 'cdata';
  value: string;
}

export interface XmlComment {
  type: 'comment';
  value: string;
}

export interface XmlProcessingInstruction {
  type: 'pi';
  target: string;
  data: string;
}

/** A DOCTYPE, kept verbatim. Its internal subset is never interpreted. */
export interface XmlDoctype {
  type: 'doctype';
  value: string;
}

export type XmlNode =
  XmlElement | XmlText | XmlCData | XmlComment | XmlProcessingInstruction | XmlDoctype;

export interface XmlDeclaration {
  version: string;
  encoding?: string;
  standalone?: string;
}

export interface XmlDocument {
  declaration?: XmlDeclaration;
  /** Comments, PIs and DOCTYPE before the root element. */
  before: XmlNode[];
  root: XmlElement;
  /** Comments and PIs after the root element. */
  after: XmlNode[];
}

/** Decodes XML bytes, honouring a UTF-8/UTF-16 BOM, UTF-16 without BOM, or the declared encoding. */
export function decodeXmlBytes(bytes: Uint8Array): string {
  const b0 = bytes[0];
  const b1 = bytes[1];
  if (b0 === 0xef && b1 === 0xbb && bytes[2] === 0xbf) {
    return new TextDecoder('utf-8').decode(bytes.subarray(3));
  }
  if (b0 === 0xff && b1 === 0xfe) return new TextDecoder('utf-16le').decode(bytes.subarray(2));
  if (b0 === 0xfe && b1 === 0xff) return new TextDecoder('utf-16be').decode(bytes.subarray(2));
  if (b0 === 0x3c && b1 === 0x00) return new TextDecoder('utf-16le').decode(bytes);
  if (b0 === 0x00 && b1 === 0x3c) return new TextDecoder('utf-16be').decode(bytes);
  const head = String.fromCharCode(...bytes.subarray(0, Math.min(bytes.length, 200)));
  const declared = /^<\?xml[^>]*\bencoding\s*=\s*["']([A-Za-z0-9._-]+)["']/.exec(head)?.[1];
  let label = 'utf-8';
  if (declared && !/^utf-?8$/i.test(declared)) {
    try {
      new TextDecoder(declared);
      label = declared;
    } catch {
      label = 'utf-8';
    }
  }
  return new TextDecoder(label).decode(bytes);
}

const ENTITIES: Record<string, string> = { lt: '<', gt: '>', amp: '&', quot: '"', apos: "'" };

function decodeEntities(text: string, offset: number): string {
  if (text.indexOf('&') < 0) return text;
  return text.replace(/&([^;&\s]*);?/g, (match, body: string, at: number) => {
    if (!match.endsWith(';')) throw new XmlParseError('Unterminated entity reference', offset + at);
    if (body.charCodeAt(0) === 35 /* # */) {
      const code =
        body[1] === 'x' || body[1] === 'X'
          ? parseInt(body.slice(2), 16)
          : parseInt(body.slice(1), 10);
      if (!Number.isFinite(code) || code < 0 || code > 0x10ffff) {
        throw new XmlParseError(`Invalid character reference &${body};`, offset + at);
      }
      return String.fromCodePoint(code);
    }
    const value = ENTITIES[body];
    if (value === undefined) throw new XmlParseError(`Unknown entity &${body};`, offset + at);
    return value;
  });
}

const NAME_END = /[\s/>=]/;

type Scope = Record<string, string>;

function isWhitespace(text: string): boolean {
  return /^[ \t\r\n]*$/.test(text);
}

/**
 * Parses XML into a lossless-enough tree: elements, attributes (in order, including namespace
 * declarations), text, CDATA, comments, PIs and DOCTYPE are all kept. Whitespace inside the root
 * element is kept as text nodes. External entities and DTDs are never processed.
 */
export function parseXml(input: string | Uint8Array): XmlDocument {
  let s = typeof input === 'string' ? input : decodeXmlBytes(input);
  if (s.charCodeAt(0) === 0xfeff) s = s.slice(1);
  if (s.indexOf('\r') >= 0) s = s.replace(/\r\n?/g, '\n');

  const rootScope: Scope = Object.create(null);
  rootScope.xml = XML_NS;
  rootScope.xmlns = XMLNS_NS;

  let declaration: XmlDeclaration | undefined;
  const before: XmlNode[] = [];
  const after: XmlNode[] = [];
  let root: XmlElement | undefined;
  const stack: XmlElement[] = [];
  const scopes: Scope[] = [rootScope];
  let i = 0;
  const len = s.length;

  const append = (node: XmlNode) => {
    const parent = stack[stack.length - 1];
    if (parent) parent.children.push(node);
    else if (root) after.push(node);
    else before.push(node);
  };

  while (i < len) {
    const lt = s.indexOf('<', i);
    const textEnd = lt < 0 ? len : lt;
    if (textEnd > i) {
      const raw = s.slice(i, textEnd);
      if (stack.length > 0) {
        append({ type: 'text', value: decodeEntities(raw, i) });
      } else if (!isWhitespace(raw)) {
        throw new XmlParseError('Text outside the root element', i);
      }
    }
    if (lt < 0) break;
    i = lt;

    if (s.startsWith('<?', i)) {
      const end = s.indexOf('?>', i + 2);
      if (end < 0) throw new XmlParseError('Unterminated processing instruction', i);
      const body = s.slice(i + 2, end);
      const m = /^([^\s?]+)\s*([\s\S]*)$/.exec(body);
      const target = m?.[1] ?? '';
      const data = m?.[2] ?? '';
      if (target === 'xml') {
        if (i !== 0 || stack.length > 0 || root) {
          throw new XmlParseError('XML declaration not at start', i);
        }
        const attrs = parseAttributes(data, i);
        declaration = { version: attrs.get('version') ?? '1.0' };
        const encoding = attrs.get('encoding');
        const standalone = attrs.get('standalone');
        if (encoding !== undefined) declaration.encoding = encoding;
        if (standalone !== undefined) declaration.standalone = standalone;
      } else {
        append({ type: 'pi', target, data });
      }
      i = end + 2;
    } else if (s.startsWith('<!--', i)) {
      const end = s.indexOf('-->', i + 4);
      if (end < 0) throw new XmlParseError('Unterminated comment', i);
      append({ type: 'comment', value: s.slice(i + 4, end) });
      i = end + 3;
    } else if (s.startsWith('<![CDATA[', i)) {
      const end = s.indexOf(']]>', i + 9);
      if (end < 0) throw new XmlParseError('Unterminated CDATA section', i);
      if (stack.length === 0) throw new XmlParseError('CDATA outside the root element', i);
      append({ type: 'cdata', value: s.slice(i + 9, end) });
      i = end + 3;
    } else if (s.startsWith('<!DOCTYPE', i)) {
      if (stack.length > 0 || root) throw new XmlParseError('Misplaced DOCTYPE', i);
      let end = s.indexOf('>', i);
      const bracket = s.indexOf('[', i);
      if (bracket >= 0 && bracket < end) {
        const close = s.indexOf(']', bracket);
        end = close < 0 ? -1 : s.indexOf('>', close);
      }
      if (end < 0) throw new XmlParseError('Unterminated DOCTYPE', i);
      before.push({ type: 'doctype', value: s.slice(i + 2, end) });
      i = end + 1;
    } else if (s.charCodeAt(i + 1) === 47 /* / */) {
      const end = s.indexOf('>', i + 2);
      if (end < 0) throw new XmlParseError('Unterminated end tag', i);
      const name = s.slice(i + 2, end).trim();
      const open = stack.pop();
      scopes.pop();
      if (!open || open.name !== name) {
        throw new XmlParseError(`Mismatched end tag </${name}>`, i);
      }
      i = end + 1;
    } else {
      i = parseStartTag(i);
    }
  }

  if (stack.length > 0) throw new XmlParseError(`Unclosed element <${stack.at(-1)!.name}>`, len);
  if (!root) throw new XmlParseError('No root element', 0);
  const doc: XmlDocument = { before, root, after };
  if (declaration) doc.declaration = declaration;
  return doc;

  function parseStartTag(start: number): number {
    let j = start + 1;
    while (j < len && !NAME_END.test(s[j]!)) j++;
    const name = s.slice(start + 1, j);
    if (!name) throw new XmlParseError('Empty element name', start);
    const attributes: XmlAttribute[] = [];
    let selfClosing = false;
    for (;;) {
      while (j < len && /\s/.test(s[j]!)) j++;
      if (j >= len) throw new XmlParseError(`Unterminated start tag <${name}>`, start);
      const c = s[j];
      if (c === '>') {
        j++;
        break;
      }
      if (c === '/' && s[j + 1] === '>') {
        selfClosing = true;
        j += 2;
        break;
      }
      const nameStart = j;
      while (j < len && !NAME_END.test(s[j]!)) j++;
      const attrName = s.slice(nameStart, j);
      while (j < len && /\s/.test(s[j]!)) j++;
      if (!attrName || s[j] !== '=') throw new XmlParseError(`Malformed attribute in <${name}>`, j);
      j++;
      while (j < len && /\s/.test(s[j]!)) j++;
      const quote = s[j];
      if (quote !== '"' && quote !== "'") throw new XmlParseError('Unquoted attribute value', j);
      const valueEnd = s.indexOf(quote, j + 1);
      if (valueEnd < 0) throw new XmlParseError('Unterminated attribute value', j);
      const raw = s.slice(j + 1, valueEnd);
      if (raw.indexOf('<') >= 0) throw new XmlParseError("'<' in attribute value", j);
      const value = decodeEntities(raw.replace(/[\t\n]/g, ' '), j + 1);
      attributes.push({ name: attrName, value });
      j = valueEnd + 1;
    }

    const parentScope = scopes[scopes.length - 1]!;
    let scope = parentScope;
    for (const a of attributes) {
      if (a.name === 'xmlns' || a.name.startsWith('xmlns:')) {
        if (scope === parentScope) scope = Object.create(parentScope) as Scope;
        scope[a.name === 'xmlns' ? '' : a.name.slice(6)] = a.value;
      }
    }
    for (const a of attributes) {
      const colon = a.name.indexOf(':');
      if (a.name === 'xmlns') a.namespace = XMLNS_NS;
      else if (colon > 0) {
        const ns = scope[a.name.slice(0, colon)];
        if (ns !== undefined) a.namespace = ns;
      }
    }
    const colon = name.indexOf(':');
    const ns = colon > 0 ? scope[name.slice(0, colon)] : scope[''];
    const element: XmlElement = { type: 'element', name, attributes, children: [] };
    if (ns) element.namespace = ns;

    if (stack.length === 0) {
      if (root) throw new XmlParseError('Multiple root elements', start);
      root = element;
    } else {
      stack[stack.length - 1]!.children.push(element);
    }
    if (!selfClosing) {
      stack.push(element);
      scopes.push(scope);
    }
    return j;
  }
}

function parseAttributes(text: string, offset: number): Map<string, string> {
  const out = new Map<string, string>();
  const re = /([^\s=]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
  for (const m of text.matchAll(re)) {
    out.set(m[1]!, decodeEntities(m[2] ?? m[3] ?? '', offset));
  }
  return out;
}

// Characters that are not allowed in XML 1.0 at all; they are dropped on output.
// eslint-disable-next-line no-control-regex
const INVALID_XML_CHARS = /[\u0000-\u0008\u000B\u000C\u000E-\u001F￾￿]/g;

/** Escapes text content. */
export function escapeText(value: string): string {
  return value
    .replace(INVALID_XML_CHARS, '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/\r/g, '&#13;');
}

/** Escapes an attribute value for use inside double quotes. */
export function escapeAttribute(value: string): string {
  return value
    .replace(INVALID_XML_CHARS, '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/\t/g, '&#9;')
    .replace(/\n/g, '&#10;')
    .replace(/\r/g, '&#13;');
}

function writeNode(node: XmlNode, out: string[]): void {
  switch (node.type) {
    case 'element': {
      out.push('<', node.name);
      for (const a of node.attributes) out.push(' ', a.name, '="', escapeAttribute(a.value), '"');
      if (node.children.length === 0) {
        out.push('/>');
      } else {
        out.push('>');
        for (const child of node.children) writeNode(child, out);
        out.push('</', node.name, '>');
      }
      break;
    }
    case 'text':
      out.push(escapeText(node.value));
      break;
    case 'cdata':
      out.push('<![CDATA[', node.value.replace(/]]>/g, ']]]]><![CDATA[>'), ']]>');
      break;
    case 'comment':
      out.push('<!--', node.value, '-->');
      break;
    case 'pi':
      out.push('<?', node.target, node.data ? ' ' + node.data : '', '?>');
      break;
    case 'doctype':
      out.push('<!', node.value, '>');
      break;
  }
}

/** Serializes a document or a single node. Documents are always written as UTF-8. */
export function serializeXml(input: XmlDocument | XmlNode): string {
  const out: string[] = [];
  if ('root' in input) {
    if (input.declaration) {
      const d = input.declaration;
      out.push(`<?xml version="${d.version}" encoding="UTF-8"`);
      if (d.standalone !== undefined) out.push(` standalone="${d.standalone}"`);
      out.push('?>\r\n');
    }
    for (const n of input.before) writeNode(n, out);
    writeNode(input.root, out);
    for (const n of input.after) writeNode(n, out);
  } else {
    writeNode(input, out);
  }
  return out.join('');
}

const encoder = new TextEncoder();

/** Serializes a document to UTF-8 bytes (no BOM). */
export function serializeXmlBytes(doc: XmlDocument): Uint8Array {
  return encoder.encode(serializeXml(doc));
}

/** Creates a document with a standard `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`. */
export function createDocument(root: XmlElement): XmlDocument {
  return {
    declaration: { version: '1.0', encoding: 'UTF-8', standalone: 'yes' },
    before: [],
    root,
    after: [],
  };
}

export type AttributeInput = Record<string, string | number | boolean | undefined>;
export type ChildInput = XmlNode | string | null | undefined | false | readonly ChildInput[];

/** Builds an element. `undefined` attributes and falsy children are skipped; strings become text. */
export function el(
  name: string,
  attrs: AttributeInput = {},
  ...children: ChildInput[]
): XmlElement {
  const attributes: XmlAttribute[] = [];
  for (const [key, value] of Object.entries(attrs)) {
    if (value !== undefined) attributes.push({ name: key, value: String(value) });
  }
  const out: XmlNode[] = [];
  const add = (c: ChildInput) => {
    if (c === null || c === undefined || c === false) return;
    if (typeof c === 'string') out.push({ type: 'text', value: c });
    else if (Array.isArray(c)) for (const x of c as readonly ChildInput[]) add(x);
    else out.push(c as XmlNode);
  };
  for (const c of children) add(c);
  return { type: 'element', name, attributes, children: out };
}

/** Local part of a qualified name (`w:p` → `p`). */
export function localName(name: string): string {
  const colon = name.indexOf(':');
  return colon < 0 ? name : name.slice(colon + 1);
}

/** Namespace URI or list of acceptable URIs (e.g. transitional and strict OOXML). */
export type NsMatch = string | readonly string[];

function nsMatches(actual: string | undefined, ns: NsMatch): boolean {
  return typeof ns === 'string' ? actual === ns : ns.includes(actual ?? '');
}

/** True when the node is an element in the given namespace. */
export function inNamespace(node: XmlNode, ns: NsMatch): node is XmlElement {
  return node.type === 'element' && nsMatches(node.namespace, ns);
}

/** True when the node is an element with the given namespace and local name. */
export function isElement(
  node: XmlNode | undefined,
  ns: NsMatch,
  local: string,
): node is XmlElement {
  return (
    node !== undefined &&
    node.type === 'element' &&
    localName(node.name) === local &&
    nsMatches(node.namespace, ns)
  );
}

/** Child elements of an element. */
export function childElements(parent: XmlElement): XmlElement[] {
  return parent.children.filter((c): c is XmlElement => c.type === 'element');
}

/** First child element with the given namespace and local name. */
export function findChild(parent: XmlElement, ns: NsMatch, local: string): XmlElement | undefined {
  for (const c of parent.children) if (isElement(c, ns, local)) return c;
  return undefined;
}

/** All child elements with the given namespace and local name. */
export function findChildren(parent: XmlElement, ns: NsMatch, local: string): XmlElement[] {
  return parent.children.filter((c): c is XmlElement => isElement(c, ns, local));
}

/** Attribute by exact qualified name, e.g. `Id` or `w:val`. */
export function getAttribute(element: XmlElement, name: string): string | undefined {
  for (const a of element.attributes) if (a.name === name) return a.value;
  return undefined;
}

/** Attribute by namespace and local name. Pass `''` for unprefixed attributes. */
export function getAttributeNS(
  element: XmlElement,
  ns: NsMatch,
  local: string,
): string | undefined {
  for (const a of element.attributes) {
    if (localName(a.name) !== local) continue;
    if (
      ns === '' ? a.namespace === undefined && !a.name.includes(':') : nsMatches(a.namespace, ns)
    ) {
      return a.value;
    }
  }
  return undefined;
}

/** Sets (or adds, at the end) an attribute by qualified name. */
export function setAttribute(element: XmlElement, name: string, value: string): void {
  const existing = element.attributes.find((a) => a.name === name);
  if (existing) existing.value = value;
  else element.attributes.push({ name, value });
}

/** Concatenated text and CDATA content of a node's subtree. */
export function textContent(node: XmlNode): string {
  if (node.type === 'text' || node.type === 'cdata') return node.value;
  if (node.type !== 'element') return '';
  let out = '';
  for (const c of node.children) out += textContent(c);
  return out;
}
