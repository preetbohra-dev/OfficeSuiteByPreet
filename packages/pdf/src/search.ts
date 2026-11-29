/** One occurrence of the search text: its page (0-based) and order on that page. */
export interface PdfMatch {
  page: number;
  index: number;
}

/**
 * Case-insensitive occurrences of `query` in each page's text, in reading order. White space
 * runs count as one space, since PDF text often breaks lines and words oddly.
 */
export function findMatches(pages: readonly string[], query: string): PdfMatch[] {
  const needle = query.trim().replace(/\s+/g, ' ').toLowerCase();
  if (!needle) return [];
  const out: PdfMatch[] = [];
  pages.forEach((text, page) => {
    const hay = text.replace(/\s+/g, ' ').toLowerCase();
    let index = 0;
    for (let at = hay.indexOf(needle); at >= 0; at = hay.indexOf(needle, at + needle.length)) {
      out.push({ page, index: index++ });
    }
  });
  return out;
}

/** The zoom (percent) at which a page of `pageWidth` points fills `available` pixels. */
export function fitWidthZoom(pageWidth: number, available: number): number {
  if (pageWidth <= 0 || available <= 0) return 100;
  // 1pt renders as 4/3 px at 100%.
  const zoom = Math.floor((available / ((pageWidth * 4) / 3)) * 100);
  return Math.min(500, Math.max(10, zoom));
}
