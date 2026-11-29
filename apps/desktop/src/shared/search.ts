/** A match inside a file's text, with some words around it. */
export interface ContentMatch {
  path: string;
  before: string;
  match: string;
  after: string;
}

/**
 * The first case-insensitive occurrence of `query` in `text`, with up to `radius` characters
 * either side (cut at word boundaries); undefined when absent. White space is collapsed.
 */
export function snippet(
  text: string,
  query: string,
  radius = 40,
): Omit<ContentMatch, 'path'> | undefined {
  const needle = query.trim().replace(/\s+/g, ' ');
  if (!needle) return undefined;
  const flat = text.replace(/\s+/g, ' ');
  const at = flat.toLowerCase().indexOf(needle.toLowerCase());
  if (at < 0) return undefined;
  let start = Math.max(0, at - radius);
  let end = Math.min(flat.length, at + needle.length + radius);
  if (start > 0) start = flat.indexOf(' ', start) + 1 || start;
  if (end < flat.length)
    end = flat.lastIndexOf(' ', end) > at + needle.length ? flat.lastIndexOf(' ', end) : end;
  return {
    before: (start > 0 ? '…' : '') + flat.slice(start, at),
    match: flat.slice(at, at + needle.length),
    after: flat.slice(at + needle.length, end) + (end < flat.length ? '…' : ''),
  };
}
