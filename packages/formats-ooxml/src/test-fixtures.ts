import { writeZip } from './zip';

const encoder = new TextEncoder();

/** Test helper: builds a ZIP from name → content, in the given order. */
export function zipOf(files: Record<string, string | Uint8Array>): Uint8Array {
  return writeZip(
    Object.entries(files).map(([name, content]) => ({
      name,
      data: typeof content === 'string' ? encoder.encode(content) : content,
    })),
  );
}

export const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';

/** Test helper: a `[Content_Types].xml` with defaults for rels/xml plus overrides. */
export function contentTypes(
  overrides: Record<string, string>,
  defaults: Record<string, string> = {},
): string {
  const defs = {
    rels: 'application/vnd.openxmlformats-package.relationships+xml',
    xml: 'application/xml',
    ...defaults,
  };
  return (
    XML_DECL +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    Object.entries(defs)
      .map(([ext, ct]) => `<Default Extension="${ext}" ContentType="${ct}"/>`)
      .join('') +
    Object.entries(overrides)
      .map(([part, ct]) => `<Override PartName="${part}" ContentType="${ct}"/>`)
      .join('') +
    '</Types>'
  );
}

/** Test helper: a .rels part from [id, type, target, external?] tuples. */
export function rels(items: [string, string, string, boolean?][]): string {
  return (
    XML_DECL +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    items
      .map(
        ([id, type, target, external]) =>
          `<Relationship Id="${id}" Type="${type}" Target="${target}"${
            external ? ' TargetMode="External"' : ''
          }/>`,
      )
      .join('') +
    '</Relationships>'
  );
}

export const R_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
