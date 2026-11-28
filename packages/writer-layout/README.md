# @workdeck/writer-layout

Pure-TypeScript, DOM-free pagination and line layout engine for Workdeck Writer (see
`docs/PLAN.md` section 3.3). It knows nothing about ProseMirror: Writer adapts its document into
this package's input model, and renders the positioned output.

## Units

Everything is in **points** (1/72 inch), as floats. Convert at the edges with the helpers in
`units.ts` (`twipsToPt`, `ptToTwips`, `emuToPt`, `inchToPt`, `mmToPt`, `cmToPt`, `pxToPt`, `ptToPx`)
and use `PAGE_SIZES` for common paper sizes.

## Input model (`model.ts`, `builders.ts`)

- `LayoutDocument` has `sections`, a `defaultFont` and a `defaultTabStop` (0.5 inch).
- `Section`: page setup (size, orientation, margins, header/footer distance), `columns`
  (count + gap), `start` (`nextPage`, `continuous`, `oddPage`, `evenPage`), `pageNumberStart`,
  `header`/`footer`/`firstPageHeader`/`firstPageFooter` block lists, and `blocks`.
- Blocks: `paragraph`, `table`, `pageBreak`, `columnBreak`. Section breaks are the boundaries
  between sections. Block indices are global: sections flattened in order.
- Paragraph content: text runs (font family/size/bold/italic; `\n` is a manual line break, `\t` a
  tab), inline images (width/height box on the baseline) and fields (`page`, `numPages`).
  Paragraph style: alignment (left/center/right/justify), left/right/first-line/hanging indents,
  space before/after, line spacing (`multiple` for single/1.5/double/any multiple, `exact`,
  `atLeast`), keep-with-next, keep-lines-together, widow/orphan control (default on), page break
  before, custom left tab stops.
- Tables: fixed column widths, optional indent and cell margins, rows of cells holding paragraphs
  (`colSpan` supported), leading `header` rows, `atLeast`/`exact` row heights.
- Offsets inside a paragraph are UTF-16 code units of the text; images and fields count as one.

## Measurement

`TextMeasurer.measure(text, font) -> { width, ascent, descent }` is the only font dependency.
Tests use `MonospaceMeasurer` (each code unit is 0.6 x size wide, ascent 0.8 x size, descent
0.2 x size). The app will plug in canvas `measureText` with HarfBuzz and the bundled
metric-compatible fonts; `CachingMeasurer` memoises any measurer.

## Algorithm

1. **Break opportunities** (`linebreak.ts`): a hand-written subset of UAX #14: spaces, mandatory
   breaks, hyphens and dashes (no break in `10-20`), opening/closing punctuation, quotes,
   no-break glue (NBSP, WJ), zero-width space, combining marks, CJK ideographs/kana/hangul (break
   between characters, not before closing punctuation or small kana), surrogate pairs.
2. **Pieces** (`lines.ts`): each paragraph is cut into measured pieces at break opportunities,
   style changes, spaces, tabs and manual breaks.
3. **Line breaking** goes through the `LineBreaker` interface. The default `greedyLineBreaker` is
   first-fit: trailing spaces hang past the right edge, tabs advance to the next custom stop, the
   hanging-indent stop or the default 0.5 inch grid, and a segment wider than the line is broken
   by character. A Knuth-Plass breaker can replace it without touching pagination.
4. **Finishing lines**: alignment, justification (spreads interior spaces after the last tab on
   every line but the paragraph's last, exposed as `wordSpacing`), adjacent runs of one font are
   merged, and line spacing is applied with the extra leading above the text, as Word does.
   Paragraph layouts are cached per block object and column width, so unchanged blocks are never
   re-measured.
5. **Pagination** (`engine.ts`) fills columns and pages:
   - space after and the next paragraph's space before add up (Word does not collapse them);
     space before is suppressed at the top of a page/column reached by natural overflow, but kept
     at the top of the document and after hard page/column/section breaks; space after may run
     past the page bottom;
   - widow/orphan control never leaves a single first or last line alone (a 3-line paragraph with
     2 lines of room moves whole);
   - keep-lines-together moves a paragraph unless it is already at the top of a column;
   - keep-with-next places the chain tentatively and, if any link crosses a column, moves the
     first paragraph to the next column (ignored when it is already at the top);
   - page-break-before, page breaks, column breaks, next/odd/even-page and continuous sections
     (a continuous section starts a new column region below the previous content);
   - headers and footers are laid out per page (so `page` fields are exact) starting at the
     header/footer distance and push the body margins when they are taller than the margin;
     `numPages` is resolved in a final pass once the page count is known;
   - table rows are placed whole, moving to the next page when they don't fit; a row taller than
     the page is split at line boundaries per cell; leading header rows repeat on each page or
     column the table continues on.
6. **Output** (`layout.ts`): `Layout.pages[]`, each with page size, the body rectangle, header,
   footer and body fragments (`line` with glyph runs and absolute x/y/baseline, `cell`
   rectangles, `image` rectangles). Every line fragment carries its source block index, cell
   reference, line index and `[start, end)` text offsets.
7. **Hit testing** (`hittest.ts`): `positionToPoint(layout, pos, measurer)` and
   `pointToPosition(layout, page, x, y, measurer)`; offsets at a wrap point map to the start of
   the next line.
8. **Incremental relayout**: `engine.relayout(doc, previous, { from, to, delta })` restarts at
   the page holding the first changed block (stepping back over keep-with-next paragraphs before
   it, and one page further when the block began on a fresh page, since a shorter block may fit
   earlier). Each page records a `BreakToken` (block, line/row, split-row state, whether space
   before is suppressed). When a new page starts with the same token, section, page number and
   body area as an old page past the changed range, the remaining old pages are reused (shifted
   by `delta`) and the result lists the changed pages. Pagination is a pure function of the state
   at each page start, which is what makes this safe: a fuzz test checks that incremental
   relayout equals a full relayout over hundreds of random edits.

## Performance (fake measurer, dev laptop)

- 100 pages: about 90 ms (test bound: 1 s).
- About 325 pages of mixed paragraphs, headings and tables: about 150 ms cold, about 6 ms
  warm with cached lines; relayout after a mid-document edit is about 2 to 13 ms depending on
  how far the change ripples. Without hard breaks, a changed line count shifts every following
  page, so the relayout runs to the end. Real measurement (canvas/HarfBuzz) dominates in practice;
  piece-level caching is what keeps it affordable.

## Known gaps vs Word

- Floating/anchored images and text wrapping around them; only inline images exist.
- Footnotes and endnotes, and column balancing at continuous section breaks.
- Table rows only split when taller than a page (no "allow row to break across pages" control),
  no vertical merge (`rowSpan`), no borders/shading geometry, nested tables, auto-fit widths or
  table alignment.
- Bidirectional text (UAX #9) and complex-script shaping (left to the measurer).
- Hyphenation (soft hyphens are break opportunities but no hyphen glyph is drawn), full UAX #14
  pair table, dictionary breaking for Thai/Lao/Khmer.
- Center/right/decimal tab stops and leaders; Word's tab-beyond-right-margin behaviour.
- Lines ending in a manual line break are justified (Word's default); the compatibility option
  that stops expanding them is not modelled.
- Fields: only `page` and `numPages`; `numPages` in body text shows a placeholder; header heights
  are measured with a provisional page count.
- Header/footer hit testing; incremental relayout assumes section properties and headers/footers
  did not change (do a full layout for those).
- Contextual spacing, "don't add space between paragraphs of the same style", snap to grid,
  page borders, line numbering.
