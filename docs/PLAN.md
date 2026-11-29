# Workdeck — Product & Engineering Plan

Status: draft v2 · 2026-11-27

## 1. Goal

**Workdeck** is a free, open-source desktop productivity suite for **Windows and macOS** that can replace Microsoft Office for everyday users.

It ships as an **installable desktop application** — an `.exe` installer on Windows and a `.dmg` on macOS. It is **not a web app**: no browser, no URL, no server, no account. It runs fully offline, works only with files on the user's own disk, registers file associations, and appears in the Start menu / Dock like any other program.

Core requirements:

- Opens, edits and saves Office files (`.docx`, `.xlsx`, `.pptx`) with high fidelity, so people can keep exchanging files with Office users.
- Familiar UI: ribbon with tabs, Quick Access Toolbar, File/backstage view, status bar, same keyboard shortcuts. A first-time user who knows Office should find things where they expect.
- **Local files only.** No cloud storage, sync service, or sign-in. Documents never leave the machine unless the user explicitly sends text to an AI provider they configured (§4).
- Adds things Office does poorly or charges extra for: native PDF editing, built-in optional AI assistant, unified local search, automatic version history.

### Decisions made

| Decision        | Choice                                                   |
| --------------- | -------------------------------------------------------- |
| Product name    | **Workdeck**                                             |
| Licence         | Open source, **Apache-2.0**                              |
| Storage         | **Local files only** — no cloud, no sync, no accounts    |
| Mail & Calendar | **Out of scope**                                         |
| Code signing    | **None** — unsigned releases, same as MeetingScribe (§7) |
| Shell           | Electron (installable app, not a web app)                |

### Honest scope note

Office has 35+ years of features. Full parity on day one is not realistic. The strategy is:

1. Cover the ~80% of features that ~95% of users touch, with excellent file fidelity.
2. Ship apps one at a time, each usable on its own.
3. Grow toward the long tail (mail merge, pivot tables, macros, etc.) by user demand.

**File-format fidelity is the hardest and most important problem.** A suite that edits beautifully but mangles a colleague's `.docx` will not replace anything. Fidelity gets its own test corpus and CI gate from week one.

## 2. Apps

| App                 | Replaces                              | Priority               |
| ------------------- | ------------------------------------- | ---------------------- |
| **Workdeck Writer** | Word                                  | P0                     |
| **Workdeck Sheets** | Excel                                 | P0                     |
| **Workdeck Slides** | PowerPoint                            | P0                     |
| **Workdeck PDF**    | Acrobat-style viewer/annotator/editor | P1                     |
| **Workdeck Notes**  | OneNote                               | P2                     |
| **Workdeck Base**   | Access                                | P3 (only if users ask) |

Mail and calendar (Outlook) are deliberately **not** part of Workdeck.

All apps live in one installed application with a shared Home screen (new document, templates, recent local files), and each document opens in its own window.

## 3. Technology decisions

### 3.1 Desktop shell: Electron + TypeScript

- Electron builds a standalone installed program (same approach as VS Code, Microsoft Teams, Slack, Discord). Its rendering engine is bundled inside the app; users never see or need a browser. Fully native stacks (Qt/C++, WinUI + SwiftUI, Rust UI toolkits) were considered and rejected: much slower to build, or weak rich-text editing support.
- **Electron** (Chromium bundled) over Tauri. Tauri uses WebView2 on Windows and WKWebView on macOS. An editor this complex depends on identical text measurement, canvas and selection behaviour on both platforms. One engine removes a whole class of cross-platform bugs. Cost: ~150 MB larger installer, acceptable for an office suite.
- **TypeScript** everywhere, strict mode.
- **React** for chrome UI (ribbon, dialogs, panes). Document surfaces render with custom canvas/DOM layout engines, not React.
- **Rust via napi-rs** only where profiling proves a need (large file parsing, formula recalculation on 1M+ cells, font shaping). Not on day one.
- No network access by default. The only outbound connections are the update check (§7) and the AI assistant when the user turns it on.

### 3.2 Monorepo

npm workspaces (ships with Node, no extra tool to install; electron-builder handles it without the hoisting workarounds pnpm needs). TypeScript project references for type-checking. Turborepo can be added later if builds get slow.

```
apps/
  desktop/            Electron main + preload, window mgmt, menus, updates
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
  search/             Local full-text index of the user's documents
  ai/                 Optional assistant integration
fidelity-corpus/      Real-world Office files + expected renders (Git LFS)
docs/
```

### 3.3 Engines

| Area                 | Approach                                                                                                | Notes                                                                                                                                                                                                   |
| -------------------- | ------------------------------------------------------------------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Writer model/editing | ProseMirror document model + custom **paginated layout engine**                                         | ProseMirror handles editing, schema, transactions. Pagination (pages, headers/footers, columns, footnotes, widow/orphan, floating images) is our own code. This is the biggest single engineering item. |
| Sheets grid          | Custom **canvas renderer** with virtualised rows/cols                                                   | DOM grids die past ~50k cells. Target: smooth scroll on 1M rows × 16k cols.                                                                                                                             |
| Formula engine       | **Own engine**, function implementations seeded from Formula.js (MIT)                                   | HyperFormula is GPLv3/commercial and incompatible with Apache-2.0 distribution. Own engine also gives exact Excel semantics (dynamic arrays, `LET`, `LAMBDA`, error propagation).                       |
| Slides               | Canvas/SVG scene graph, shared text engine with Writer                                                  | Animations and transitions via Web Animations API in the player.                                                                                                                                        |
| OOXML                | Own reader/writer on top of a streaming zip + XML lib                                                   | ExcelJS (MIT) and PptxGenJS (MIT) are useful references, but round-trip preservation of unknown XML needs our own layer. Rule: **never drop XML we don't understand** — store and re-emit it.           |
| PDF                  | pdf.js (Apache-2.0) for render; own export from layout engines                                          | Export from our layout so PDF matches the screen.                                                                                                                                                       |
| Fonts                | Bundle metric-compatible fonts (Carlito ≈ Calibri, Caladea ≈ Cambria, Liberation ≈ Arial/Times/Courier) | Without these, Office documents re-flow and page counts change.                                                                                                                                         |

### 3.4 UI system

- Ribbon layout, tab names, group order and shortcuts follow Office conventions (Home, Insert, Draw, Design, Layout, References, Review, View, Help). Function and placement are fine to match; **do not copy Microsoft artwork, logos, product names or pixel-exact visuals.**
- Icons: **Fluent UI System Icons (MIT)** as base, plus our own Workdeck branding.
- Backstage (File tab): New, Open, Save, Save As, Print, Export, Info, Options. Open/Save use the native OS file dialogs.
- Status bar: page/word count, zoom slider, view switchers.
- Command palette ("Tell me what you want to do") from day one: searches every command.
- Light/dark/system themes; high-contrast mode.
- Platform conventions respected: macOS global menu bar and `Cmd` shortcuts, Windows `Ctrl` + `Alt` KeyTips (press `Alt`, letters appear on ribbon).
- Accessibility: full keyboard reach, screen reader support (UIA on Windows, VoiceOver on macOS via Chromium accessibility tree), WCAG 2.2 AA.

## 4. Features beyond Office

1. **Native PDF editing** — edit text, reorder pages, fill/sign forms, included free.
2. **AI assistant in every app** — draft/rewrite text, explain or write formulas, build charts from a sentence, turn a document into a deck. **Off by default.** The user brings their own API key or points it at a local model (e.g. Ollama) so nothing leaves the machine. The UI shows clearly when text is about to be sent to a remote provider.
3. **Universal local search** — full-text search across every document in folders the user picks, including inside files. Index stored locally.
4. **Version history for local files** — automatic snapshots stored next to the app data, diff view, restore.
5. **Crash-safe autosave and recovery** — no cloud needed.
6. **Scripting in JavaScript/TypeScript** — modern macro language with a recorder; VBA import with best-effort translation later.
7. **Markdown in/out** for Writer; **CSV/Parquet/JSON** import in Sheets.
8. **Privacy** — no telemetry, no accounts.

## 5. Roadmap

Time estimates assume one developer working with Claude Code. Each phase ends with a usable release.

### Phase 0 — Foundation (≈ 4 weeks)

- Monorepo, lint/format, strict TS, Vitest, Playwright-for-Electron.
- Node `.gitignore`, Prettier, EditorConfig, LF line endings.
- Electron shell: Home screen, recent local files, multi-window, native menus, native file dialogs.
- `packages/ui`: ribbon, backstage, QAT, status bar, theme, command palette skeleton.
- `packages/core`: command registry, undo/redo stack, shortcut map, settings store.
- CI on GitHub Actions: Windows + macOS matrix, unit + e2e tests.
- Release workflow: build unsigned `.exe` and `.dmg` and publish to GitHub Releases on a `v*` tag (§7).
- Open-source hygiene: `CONTRIBUTING.md`, issue/PR templates, `CODE_OF_CONDUCT.md`, dependency licence check in CI.

### Phase 1 — Writer MVP (≈ 10–12 weeks)

- Text formatting, paragraph styles, lists, tables, images, page setup, headers/footers, page numbers.
- Pagination layout engine.
- Find & replace, spell check (Hunspell dictionaries), word count.
- `.docx` open/save with round-trip preservation; `.txt`, `.md`, `.pdf` export.
- Print, autosave, crash recovery.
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

### Phase 4 — Fidelity & depth (≈ 8 weeks focused, then ongoing)

- Writer: track changes, comments, footnotes/endnotes, TOC, section breaks, columns, SmartArt (render), equations (OMML ↔ MathML).
- Sheets: pivot tables, named ranges, dynamic arrays, `XLOOKUP`/`LET`/`LAMBDA`, 400+ functions.
- Slides: SmartArt, full animation set, media embedding.
- ODF formats (`.odt`/`.ods`/`.odp`).
- Corpus grows to 2,000+ files; fidelity score is a release gate.

### Phase 5 — PDF, search, history, AI (≈ 8–10 weeks)

- PDF app: view, annotate, fill forms, sign, page ops, text edit.
- Universal local search.
- Version history.
- AI assistant pane across apps (BYO key or local model).

### Phase 6 — Notes & long tail

- Notes: notebooks/sections/pages stored as local files, free-form canvas, ink, OneNote import (best effort).
- Macro recorder + JS scripting API, VBA translation.
- Mail merge (from local data sources), citations/bibliography.
- Extension API.
- Base (Access-like) only if user demand shows up.

**Rough total to a credible Word/Excel/PowerPoint replacement: 12–15 months.**

## 6. Quality strategy

- **Fidelity corpus** (`fidelity-corpus/`, Git LFS): real documents plus reference PDFs rendered by Office. CI renders each file with our engine and pixel-diffs. Score tracked per release. Only files we have the right to publish go in the public repo.
- **Round-trip tests**: open → save → reopen and validate XML against the OOXML schemas; unknown parts must survive byte-for-byte.
- **Formula conformance**: test sheets with Excel-computed expected values for every function.
- **Performance budgets** in CI: cold start < 2 s, open 100-page `.docx` < 1 s, scroll 1M-row sheet at 60 fps, recalc 100k formulas < 500 ms.
- **E2E**: Playwright drives the packaged Electron app on both OSes, as MeetingScribe's release workflow checks the packaged program before publishing.
- Every change goes through a PR with passing CI before merge.

## 7. Distribution (unsigned, same as MeetingScribe)

Releases are **not code-signed or notarized**. This keeps the project free to build and publish.

- **Build:** electron-builder in GitHub Actions on `windows-latest` and `macos-latest`.
  - Windows: NSIS `.exe` installer (per-user, no admin rights) + portable `.zip`.
  - macOS: `.dmg` + `.zip`, universal (Apple silicon + Intel). The app is **ad-hoc signed** (`codesign --sign -`), which is free and required for Apple silicon to run it at all. This is not a Developer ID signature, and the app is not notarized.
- **Publish:** pushing a `v*` tag builds, tests the packaged app, and creates a GitHub Release with the files. Manual runs and `desktop-*` branches build without releasing, for testing installers.
- **First-run warnings**, documented in the README:
  - Windows: on the SmartScreen window choose **More info**, then **Run anyway**.
  - Windows 11 with **Smart App Control** on blocks unsigned apps with no override. Verified 2026-11-27: the packaged `Workdeck.exe` is blocked on such a PC. Decision: stay unsigned and document it; affected users must turn Smart App Control off (Windows cannot turn it back on without a reset). Signing (e.g. Azure Trusted Signing) is the only fix and can be added to `release.yml` later.
  - Mac: drag Workdeck to Applications and open it. When macOS refuses, go to **System Settings > Privacy & Security**, scroll down and choose **Open Anyway**.
- **Updates:** Workdeck checks GitHub Releases for a newer version (can be turned off).
  - Windows: electron-updater downloads and installs the update in place; this works for unsigned NSIS builds.
  - Mac: in-place auto-update (Squirrel.Mac) requires a Developer ID signature, so the Mac app shows a "new version available" prompt that opens the download instead.
- **File associations:** `.docx/.xlsx/.pptx/.odt/...` offered as an opt-in during install, never taken over silently.
- If signing is wanted later, the workflow gains a signing step; nothing else changes.

## 8. Risks

| Risk                         | Impact                                                                                           | Mitigation                                                                       |
| ---------------------------- | ------------------------------------------------------------------------------------------------ | -------------------------------------------------------------------------------- |
| Format fidelity gaps         | Users bounce after one broken file                                                               | Corpus-driven CI gate; preserve unknown XML; metric-compatible fonts             |
| Pagination engine complexity | Writer schedule slips                                                                            | Start layout engine in Phase 0 spike; keep model/layout separate                 |
| Unsigned-app warnings        | Some users stop at the SmartScreen/Gatekeeper prompt; Smart App Control PCs cannot run it at all | Clear README instructions; add Windows signing if Smart App Control users matter |
| Electron memory footprint    | Feels heavy vs native                                                                            | Lazy-load apps, share one renderer per app type, profile early                   |
| Licence contamination        | Can't ship under Apache-2.0                                                                      | Only MIT/BSD/Apache-compatible deps; licence check in CI                         |
| Trademark                    | Legal trouble                                                                                    | No Microsoft names/logos/icons; "opens Microsoft Office files" wording only      |
| Scope creep                  | Nothing ships                                                                                    | Phase gates; each app releasable alone                                           |

## 9. Open items

1. The GitHub repository was made **public** on 2026-11-28 (also makes GitHub Actions free). It is still named `OfficeSuiteByPreet`; renaming it to `workdeck` is optional.

## 10. Immediate next steps

1. Merge this plan.
2. Phase 0 PR: monorepo scaffold, tooling, Node `.gitignore`, CI matrix.
3. Phase 0 PR: Electron shell + Home screen.
4. Phase 0 PR: unsigned release workflow (`.exe` + `.dmg` on `v*` tags).
5. Phase 0 PR: ribbon/backstage UI kit.
6. Phase 0 spike: Writer pagination prototype, to de-risk Phase 1 early.
