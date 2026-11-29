# Contributing to Workdeck

Thanks for helping build Workdeck. This guide covers how to set up the repo, how the code is
organised, and what a pull request needs before it can be merged.

By taking part you agree to follow our [Code of Conduct](CODE_OF_CONDUCT.md). To report a
security problem, follow [SECURITY.md](SECURITY.md) instead of opening an issue.

## Set up

You need **Node.js 24** (it includes npm) and Git. Windows and macOS are both supported for
development.

```sh
git clone https://github.com/preetbohra-dev/OfficeSuiteByPreet.git
cd OfficeSuiteByPreet
npm install
npm run check
```

`npm run check` runs everything CI runs: Prettier format check, ESLint, TypeScript type-check and
the Vitest unit tests. Other useful scripts:

| Command                            | What it does                                                      |
| ---------------------------------- | ----------------------------------------------------------------- |
| `npm run format`                   | Format every file with Prettier                                   |
| `npm run corpus`                   | Open and re-save ~580 real Office files; fails if any regress     |
| `npm run corpus:update`            | Record improvements in `fidelity-corpus/baseline.json`            |
| `npm test`                         | Run unit tests once                                               |
| `npm run typecheck`                | Type-check all projects (`tsc -b`)                                |
| `npm run licenses`                 | Check every dependency's licence (see below)                      |
| `npm run dev -w @workdeck/desktop` | Start the desktop app in development (once `apps/desktop` exists) |

## Repository layout

Workdeck is an npm workspaces monorepo. See [docs/PLAN.md](docs/PLAN.md) for the full plan.

```
apps/
  desktop/        Electron main + preload, windows, menus, updates
packages/
  core/           Command system, undo/redo, shortcuts, settings, i18n
  ...             ui, writer, sheets, formula, slides, formats-ooxml, pdf, search, ai (planned)
scripts/          Repo tooling (for example the licence check)
docs/             Plan and design notes
```

Packages are named `@workdeck/<name>`. Apps depend on packages; packages never depend on apps.

## Coding conventions

- **TypeScript, strict mode**, everywhere. Avoid `any`; prefer precise types.
- **Prettier** formats all code and docs (`printWidth` 100, single quotes, trailing commas). Run
  `npm run format` before committing. Don't hand-format against it.
- **ESLint** must pass with no errors.
- **Tests live next to the code** as `*.test.ts` (for example `src/commands.ts` and
  `src/commands.test.ts`), using Vitest. New behaviour needs tests; bug fixes need a test that
  fails without the fix.
- Keep the app **offline by default**. Don't add network calls except the update check and the
  opt-in AI assistant described in the plan.

### The fidelity rule

**Never drop OOXML we don't understand.** When reading `.docx`, `.xlsx` or `.pptx`, any element,
attribute or part that Workdeck doesn't model must be stored and written back out unchanged on
save. A user who opens and saves a colleague's file must not lose anything they didn't touch.
Changes to `formats-ooxml` need round-trip tests (open, save, reopen) that show unknown content
survives.

### Dependencies

Only add dependencies whose licences are compatible with Apache-2.0: **MIT, BSD, Apache-2.0,
ISC** and similar permissive licences. No GPL, LGPL, AGPL or other copyleft licences in anything
that ships in the app. (MPL-2.0 is accepted for dev-only build and test tools.)

`npm run licenses` runs [scripts/check-licenses.mjs](scripts/check-licenses.mjs), which checks
every installed package against an allowlist. It also runs in CI. If a known-good package has no
licence field, add it to the `EXCEPTIONS` map in that script with a comment explaining why, and
call it out in your pull request.

Prefer fewer, well-maintained dependencies. Explain any new dependency in the PR description.

## Pull requests

- **Every change goes through a pull request**, including changes by maintainers. Nobody pushes
  straight to `main`.
- **CI must pass on both Windows and macOS** before merging.
- **Conventional Commits** for commit messages and PR titles, for example
  `feat(writer): add page breaks`, `fix(sheets): keep column widths on save`, `docs: ...`,
  `chore: ...`, `test: ...`, `refactor: ...`. PRs are squash-merged, so the PR title becomes the
  commit on `main`.
- Keep PRs focused: one change per PR. Fill in the pull request template (summary, test plan,
  checklist).
- For larger features, open an issue first to agree on the approach.

### Reporting bugs

Use the issue templates. For file fidelity bugs (a document looks wrong or loses content), please
attach the file if you can share it; it is the fastest way for us to fix the problem.

## Licence of contributions

Workdeck is licensed under the [Apache License 2.0](LICENSE). By submitting a contribution you
agree that it is licensed under the same licence ("inbound = outbound"), as described in section 5
of the Apache License. You must have the right to submit the code you contribute. There is no
separate contributor licence agreement.
