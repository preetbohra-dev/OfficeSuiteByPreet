# OfficeSuiteByPreet — Product & Engineering Plan

Status: draft v1 · 2026-11-27

## 1. Goal

A desktop productivity suite for **Windows and macOS** that can replace Microsoft Office for everyday users.

It ships as an **installable native desktop application** — a signed `.exe`/MSIX installer on Windows and a signed `.dmg` on macOS. It is **not a web app**: no browser, no URL, no server required. It runs fully offline, works with files on disk, registers file associations, and appears in the Start menu / Dock like any other program.

Core requirements:

- Opens, edits and saves Office files (`.docx`, `.xlsx`, `.pptx`) with high fidelity, so people can keep exchanging files with Office users.
- Familiar UI: ribbon with tabs, Quick Access Toolbar, File/backstage view, status bar, same keyboard shortcuts. A first-time user who knows Office should find things where they expect.
- Adds things Office does poorly or charges extra for: local-first real-time collaboration without a mandatory cloud account, built-in AI assistant, native PDF editing, unified search across all documents.

### Honest scope note

Office has 35+ years of features. Full parity on day one is not realistic. The strategy is:

1. Cover the ~80% of features that ~95% of users touch, with excellent file fidelity.
2. Ship apps one at a time, each usable on its own.
3. Grow toward the long tail (mail merge, pivot tables, VBA-like macros, etc.) by usage data.

**File-format fidelity is the hardest and most important problem.** A suite that edits beautifully but mangles a colleague's `.docx` will not replace anything. Fidelity gets its own test corpus and CI gate from week one.

## 2. Apps

| App (working name) | Replaces | Priority |
|---|---|---|
| **Writer** | Word | P0 |
| **Sheets** | Excel | P0 |
| **Slides** | PowerPoint | P0 |
| **PDF** | Acrobat-style viewer/annotator/editor | P1 |
| **Mail & Calendar** | Outlook | P2 |
| **Notes** | OneNote | P2 |
| **Base** | Access | P3 (may never ship; low demand) |

All apps live in one installed application with a shared Start screen ("Home"), like the Microsoft 365 app, and can also open in their own windows.

## 3. Technology decisions

### 3.1 Desktop shell: Electron + TypeScript

- Electron builds a standalone installed program (same approach as VS Code, Microsoft Teams, Slack, Discord). Its rendering engine is bundled inside the app; users never see or need a browser. Fully native stacks (Qt/C++, WinUI + SwiftUI, Rust UI toolkits) were considered and rejected: much slower to build, or weak rich-text editing support.
- **Electron** (Chromium bundled) over Tauri. Tauri uses WebView2 on Windows and WKWebView on macOS. An editor this complex depends on identical text measurement, canvas and selection behaviour on both platforms. One engine removes a whole class of cross-platform bugs. Cost: ~150 MB larger installer, acceptable for an office suite.
- **TypeScript** everywhere, strict mode.
- **React** for chrome UI (ribbon, dialogs, panes). Document surfaces render with custom canvas/DOM layout engines, not React.
- **Rust via napi-rs** only where profiling proves a need (large file parsing, formula recalculation on 1M+ cells, font shaping). Not on day one.

### 3.2 Monorepo

`pnpm` workspaces + Turborepo.

```
apps/
  desktop/            Electron main + preload, window mgmt, menus, auto-update
packages/
  ui/                 Ribbon, backstage, QAT, dialogs, theme, icons
  core/               Command system, undo/redo, shortcuts, settings, i18n
  writer/             Word processor: model, pagination layout, editor
  sheets/             Spreadsheet: grid renderer, cell model, UI
  formula/            Formula parser + calc engine (Excel-compatible)
  slides/             Presentation editor + slideshow player
  formats-ooxml/      docx/xlsx/pptx read/write
  formats-odf/        odt/ods/odp (later)
  pdf/                PDF render (pdf.js) + export + annotate
  collab/             CRDT sync (Yjs), presence, comments
  ai/                 Assistant integration
fidelity-corpus/      Real-world Office files + expected renders (Git LFS)
docs/
```

### 3.3 Engines

| Area | Approach | Notes |
|---|---|---|
| Writer model/editing | ProseMirror document model + custom **paginated layout engine** | ProseMirror handles editing, schema, transactions. Pagination (pages, headers/footers, columns, footnotes, widow/orphan, floating images) is our own code. This is the biggest single engineering item. |
| Sheets grid | Custom **canvas renderer** with virtualised rows/cols | DOM grids die past ~50k cells. Target: smooth scroll on 1M rows × 16k cols. |
| Formula engine | **Own engine**, function implementations seeded from Formula.js (MIT) | HyperFormula is GPLv3/commercial; it would force GPL on the whole suite. Own engine also gives exact Excel semantics (dynamic arrays, `LET`, `LAMBDA`, error propagation). |
| Slides | Canvas/SVG scene graph, shared text engine with Writer | Animations and transitions via Web Animations API in the player. |
| OOXML | Own reader/writer on top of a streaming zip + XML lib | Libraries like ExcelJS (MIT) and PptxGenJS (MIT) are useful references or bootstraps, but round-trip preservation of unknown XML needs our own layer. Rule: **never drop XML we don't understand** — store and re-emit it. |
| PDF | pdf.js (Apache-2.0) for render; own export from layout engines | Export from our layout so PDF matches the screen. |
| Collaboration | Yjs (MIT) CRDT, y-prosemirror for Writer | Works peer-to-peer on LAN, via a self-hostable relay, or our optional cloud. |
| Fonts | Bundle metric-compatible fonts (Carlito ≈ Calibri, Caladea ≈ Cambria, Liberation ≈ Arial/Times/Courier) | Without these, Office documents re-flow and page counts change. |

### 3.4 UI system

- Ribbon layout, tab names, group order and shortcuts follow Office conventions (Home, Insert, Draw, Design, Layout, References, Review, View, Help). Function and placement are fine to match; **do not copy Microsoft artwork, logos, product names or pixel-exact visuals.**
- Icons: **Fluent UI System Icons (MIT)** as base, plus our own for app branding.
- Backstage (File tab): New, Open, Save, Save As, Print, Share, Export, Info, Options.
- Status bar: page/word count, zoom slider, view switchers.
- Command palette ("Tell me what you want to do") from day one: searches every command.
- Light/dark/system themes; high-contrast mode.
- Platform conventions respected: macOS global menu bar and `Cmd` shortcuts, Windows `Ctrl` + `Alt` KeyTips (press `Alt`, letters appear on ribbon).
- Accessibility: full keyboard reach, screen reader support (UIA on Windows, VoiceOver on macOS via Chromium accessibility tree), WCAG 2.2 AA.

## 4. Features beyond Office ("more")

1. **Local-first collaboration** — real-time co-editing over LAN or self-hosted relay; no Microsoft-style account required.
2. **AI assistant in every app** — draft/rewrite text, explain or write formulas, build charts from a sentence, turn a document into a deck. Bring-your-own API key or our hosted option; off by default, clearly labelled when data leaves the machine.
3. **Native PDF editing** — edit text, reorder pages, fill/sign forms, included free.
4. **Universal search** — full-text search across every local document, including inside files.
5. **Version history for local files** — automatic snapshots, diff view, restore.
6. **Scripting in JavaScript/TypeScript** — modern macro language with a recorder; VBA import with best-effort translation later.
7. **Markdown in/out** for Writer; **CSV/Parquet/JSON** connectors in Sheets.
8. **Privacy** — no telemetry without opt-in.

## 5. Roadmap

Time estimates assume one developer working with Claude Code. Each phase ends with a usable release.

### Phase 0 — Foundation (≈ 4 weeks)
- Monorepo, lint/format, strict TS, Vitest, Playwright-for-Electron.
- Node `.gitignore` (current one is a Python template).
- Electron shell: Home screen, recent files, multi-window, native menus.
- `packages/ui`: ribbon, backstage, QAT, status bar, theme, command palette skeleton.
- `packages/core`: command registry, undo/redo stack, shortcut map, settings store.
- CI on GitHub Actions: Windows + macOS matrix, unit + e2e tests, build installers.
- Packaging: electron-builder → `.exe`/MSIX (Windows), `.dmg` universal arm64+x64 (macOS). Auto-update via GitHub Releases.
- Code signing set up early (see §7).

### Phase 1 — Writer MVP (≈ 10–12 weeks)
- Text formatting, paragraph styles, lists, tables, images, page setup, headers/footers, page numbers.
- Pagination layout engine.
- Find & replace, spell check (Hunspell dictionaries), word count.
- `.docx` open/save with round-trip preservation; `.txt`, `.md`, `.pdf` export.
- Print.
- Fidelity corpus: first 200 real `.docx` files, pixel-diff against reference renders.

### Phase 2 — Sheets MVP (≈ 10–12 weeks)
- Canvas grid, multiple sheets, cell formatting, number formats, freeze panes, merge, autofill.
- Formula engine: top ~150 Excel functions, dependency graph, incremental recalc.
- Sort, filter, conditional formatting, data validation.
- Charts (column, bar, line, pie, scatter, area).
- `.xlsx` and `.csv` open/save.

### Phase 3 — Slides MVP (≈ 8–10 weeks)
- Slide editor, layouts, masters, themes, shapes, text boxes, images, tables, charts (reuse Sheets charts).
- Slide sorter, presenter view with notes and timer, slideshow on second display.
- Transitions and basic animations.
- `.pptx` open/save; export PDF.

### Phase 4 — Fidelity & depth (ongoing, ≈ 8 weeks focused)
- Writer: track changes, comments, footnotes/endnotes, TOC, section breaks, columns, SmartArt (render), equations (OMML ↔ MathML).
- Sheets: pivot tables, named ranges, dynamic arrays, `XLOOKUP`/`LET`/`LAMBDA`, 400+ functions.
- Slides: SmartArt, full animation set, media embedding.
- ODF formats (`.odt`/`.ods`/`.odp`).
- Corpus grows to 2,000+ files; fidelity score is a release gate.

### Phase 5 — Collaboration & AI (≈ 8 weeks)
- Yjs integration, presence cursors, comments threads, share via link/LAN.
- Self-hostable relay server (Docker).
- AI assistant pane across apps.
- Version history.

### Phase 6 — PDF, Mail & Calendar, Notes (≈ 12+ weeks)
- PDF app: view, annotate, fill forms, sign, page ops, text edit.
- Mail & Calendar: IMAP/SMTP, Gmail API, Microsoft Graph (Exchange/Outlook.com), CalDAV/CardDAV, `.ics`, `.eml`/`.msg` import.
- Notes: notebooks/sections/pages, free-form canvas, ink, OneNote import (best effort).

### Phase 7 — Long tail
- Macro recorder + JS scripting API, VBA translation.
- Mail merge, citations/bibliography, Power Query-like data import.
- Add-in/extension API.
- Base (Access-like) only if user demand shows up.

**Rough total to a credible Word/Excel/PowerPoint replacement: 12–15 months.** Mail, Notes and long-tail features follow.

## 6. Quality strategy

- **Fidelity corpus** (`fidelity-corpus/`, Git LFS): real documents plus reference PDFs rendered by Office. CI renders each file with our engine and pixel-diffs. Score tracked per release.
- **Round-trip tests**: open → save → reopen in our app and validate XML against the OOXML schemas; unknown parts must survive byte-for-byte.
- **Formula conformance**: test sheets with Excel-computed expected values for every function.
- **Performance budgets** in CI: cold start < 2 s, open 100-page `.docx` < 1 s, scroll 1M-row sheet at 60 fps, recalc 100k formulas < 500 ms.
- **E2E**: Playwright drives the Electron app on both OSes.
- Every change goes through a PR with passing CI before merge.

## 7. Distribution

- **Windows**: code-signing via Azure Trusted Signing (cheapest current option for SmartScreen trust). MSIX + classic NSIS installer. File associations for `.docx/.xlsx/.pptx/.odt/...` (opt-in during install, never hijacked).
- **macOS**: Apple Developer Program ($99/yr), Developer ID signing + notarization, universal binary. Optional Mac App Store build later (sandbox constraints).
- Auto-update channels: stable / beta.

## 8. Risks

| Risk | Impact | Mitigation |
|---|---|---|
| Format fidelity gaps | Users bounce after one broken file | Corpus-driven CI gate; preserve unknown XML; metric-compatible fonts |
| Pagination engine complexity | Writer schedule slips | Start layout engine in Phase 0 spike; keep model/layout separate |
| Electron memory footprint | Feels heavy vs native | One process per window group, lazy-load apps, profile early |
| Licence contamination | Can't ship under Apache-2.0 | Only MIT/BSD/Apache deps; licence check in CI (`license-checker`) |
| Trademark | Legal trouble | No Microsoft names/logos/icons; own brand; "compatible with Microsoft Office files" wording only |
| Scope creep | Nothing ships | Phase gates; each app releasable alone |

## 9. Decisions needed from the owner

1. **Product name / brand** — "OfficeSuiteByPreet" is fine as a repo name; a public product name should avoid "Office".
2. **Licence & business model** — repo is Apache-2.0 and private. Open source the app? Free + paid cloud/AI? One-time purchase?
3. **Cloud** — offer our own sync/storage service, or local + self-hosted relay only?
4. **Mail & Calendar** — in scope for v1, or after the core three ship?
5. **Budget for signing** — Apple Developer ($99/yr) and Windows signing (~$10/month) are needed before any public release.

## 10. Immediate next steps

1. Merge this plan.
2. Phase 0 PR #1: monorepo scaffold, tooling, Node `.gitignore`, CI matrix.
3. Phase 0 PR #2: Electron shell + Home screen.
4. Phase 0 PR #3: ribbon/backstage UI kit.
5. Phase 0 spike: Writer pagination prototype, to de-risk Phase 1 early.
