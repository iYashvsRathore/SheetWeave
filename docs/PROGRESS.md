# Progress

| Phase | Deliverable | Status |
| --- | --- | --- |
| 1 | Scaffold, npm scripts, `docs/ARCHITECTURE.md`, fixture generator | **Done** (2026-12-16) |
| 2 | Diff and merge engine | Not started |
| 3 | Workbook writer | Not started |
| 4 | Merge window | Not started |
| 5 | Git integration and packaging | Not started |
| 6 | Release hardening | Not started |

## Phase 1: scaffold and fixtures

### What was done

- **Scaffold.** `package.json` with pinned dev dependencies, strict `tsconfig.json`, esbuild bundling
  (`esbuild.mjs`), ESLint flat config (`typescript-eslint` strict type-checked), Vitest with v8 coverage, and
  an `@vscode/test-electron` + mocha integration runner. npm scripts: `build`, `lint`, `test`,
  `test:integration`, `package`, plus `fixtures` and `sample-repo`.
- **Manifest.** Lazy activation (no activation events; contributed commands activate on use),
  `extensionKind: ["workspace"]`, untrusted and virtual workspaces declared unsupported with reasons,
  localised strings in `package.nls.json` and `l10n/bundle.l10n.json`.
- **Extension.** `src/extension.ts` creates a `LogOutputChannel` and registers **Excel Merge: Show Log**
  through the shared error boundary (`src/host/errorBoundary.ts`). Typed errors with stable codes live in
  `src/shared/errors.ts`. Logs withhold the message text of unknown errors so workbook data cannot leak.
- **Architecture.** `docs/ARCHITECTURE.md`: layers and import rules, data flow, merge model, merge window
  layout from the mockup, the patch-based save pipeline, security, testing and risks.
- **Fixture generator** (`test/fixtures/generator`, independent of `src/ooxml`):
  - an OOXML writer for sheets, shared strings, styles, tables, charts, pivot tables (cache definition,
    records, table), conditional formatting, data validation, merged cells, defined names, autofilter,
    shared formulas, calcChain and macro-enabled workbooks;
  - a CFB (OLE compound file) writer and an [MS-OVBA] `vbaProject.bin` writer (compression, `dir` stream,
    PROJECT/PROJECTwm streams, encrypted protection values);
  - scenarios: acceptance (100 → 120 / 110 rows, using the mockup's values), three conflicting sheets
    (`sales-report.xlsx`, matching the mockup tabs), same cell, delete versus edit, renamed / added / deleted
    sheets, inserted column, duplicate rows, add/add, modify/delete, the rich `.xlsm`, and 50,000 rows;
  - invalid inputs: truncated zip, not a zip, encrypted, `.xls`, `.xlsb`, a 1 GiB zip bomb, billion laughs,
    external entity.
  - `npm run fixtures` writes everything plus `manifest.json` to `test/fixtures/generated/` (about 16 s).
- **Sample repositories.** `npm run sample-repo [-- --mode merge|rebase|cherry-pick|stash-pop | --all]`
  builds real git repositories under `samples/`. Every workbook is left conflicted and the script checks the
  index stages (1,2,3 for content conflicts; 2,3 for add/add; 1,2 for modify/delete). Git runs through
  `execFile` with an argument array, isolated from global and system git config.
- **Excel check.** `scripts/verify-fixtures-excel.ps1` (optional, Windows with Excel) opens every scenario
  workbook with macros force-disabled and compares sheets, last rows, charts, pivot tables, tables and the
  VBA project against `manifest.json`.
- **CI.** `.github/workflows/ci.yml` runs build, lint, unit tests, integration tests, `npm audit` and
  packaging on Windows, macOS and Linux.

### Evidence (all run on 2026-12-16, Windows, Node 24.18)

| Check | Result |
| --- | --- |
| `npm run build` | pass |
| `npm run lint` | pass, 0 problems |
| `npm test` | 6 files, 102 tests pass |
| `npm run test:integration` (VS Code 1.150.0) | 3 passing: installed and inactive until needed, activates and registers `excelMerge.showLog`, command runs |
| `npm run fixtures` | 11 scenarios and 8 invalid inputs written |
| `npm run sample-repo -- --all` | merge, rebase, cherry-pick and stash-pop repositories created, stages verified (`git status`: `UU`, `AA`, `UD`) |
| `scripts/verify-fixtures-excel.ps1` | 31 of 31 workbooks open in Excel with the expected sheets, rows, chart, pivot table, table and VBA project; no repair logs |
| Negative control for the Excel check | deliberately broken workbooks (bad shared string index, bad pivot field) are reported as FAIL |
| `olevba` (oletools 0.60.2) on `rich-features/base.xlsm` | parses the VBA project and recovers all six modules and the Module1 source |
| MS-OVBA compression | matches both examples in [MS-OVBA] 3.2 (revision 15.0) byte for byte |
| `npm run package` | `.vsix` with 8 files: `dist/extension.js`, manifest, nls, l10n, readme, license. No source maps, sources or fixtures |
| `npm audit --audit-level=high` | pass. 4 moderate findings, all in dev tooling (minimatch/glob under `@vscode/vsce` and `mocha`) |

### Decisions

- **TypeScript 6.0.3, not 7.0.2.** `typescript-eslint` 8.76.0 supports TypeScript `<6.1.0`.
- **Minimum VS Code 1.150.0** (chosen by the user). Integration tests run on exactly that version; set
  `VSCODE_TEST_VERSION=stable` to test the latest.
- **License MIT**, publisher `IvsYashRathore` (as set in `package.json`). The LICENSE copyright line uses the
  publisher name.
- **Dependencies added** (all dev, all pinned): `fflate` 0.8.4 (MIT; zip for fixtures, becomes runtime in
  phase 3), `fast-xml-parser` 5.12.1 and `fast-xml-validator` 1.4.4 (MIT; test-only read-back and
  well-formedness checks), plus the toolchain (TypeScript Apache-2.0; esbuild, Vitest, ESLint,
  typescript-eslint, mocha, `@vscode/test-electron`, `@vscode/vsce`, globals: MIT).
- **Fixtures are generated, not committed.** `test/fixtures/generated/` and `samples/` are gitignored. The
  generator is deterministic (fixed zip timestamps, seeded data), so output is byte-identical between runs.
- **Generated directories are protected.** Output folders get a `.excel-merge-generated` marker; the scripts
  refuse to delete a non-empty folder without it.
- **The mockup** is `docs/Excel Merge Resolver — Merge Window Mockup.html` (no `docs/mockup.png`). Its layout
  is written down in `docs/ARCHITECTURE.md` section 5. (The mockup was replaced after phase 1; see
  "Requirement changes after phase 1".)

### Known limits

- `encrypted.xlsx`, `legacy.xls` and `binary.xlsb` have the right container structure for detection tests;
  they are not openable workbooks.
- The stash-pop sample repository covers content conflicts only. git stash cannot reproduce add/add or
  modify/delete the way a merge does.
- `package.json` has no `repository` field, so vsce prints a warning when packaging. Add the URL before phase 5.
- The CI workflow has not run yet: the repository has no commits or remote.
- npm deferred the install scripts of `esbuild` and `@vscode/vsce-sign` (`allow-scripts`). esbuild works
  through its platform package. Signing is unused.
- The 90% branch-coverage gate for `src/engine` and `src/ooxml` is configured, but both folders are still empty.

### Production standards check (phase 1)

| Standard | Status |
| --- | --- |
| 1. Modal confirmations named after the action, `excelMerge.confirmHunkActions` | Not yet applicable (no consequential actions yet) |
| 1. Visible feedback for every action; no stacked toasts | Met for Show Log; de-duplication implemented and tested in the error boundary |
| 2. One error boundary; no unhandled rejections or silent catches | Met for every registered command (one so far) |
| 2. Typed errors with stable codes, file-changed statement, next step, Retry and Show Log | Met (framework and tests) |
| 2. Failure cases (git missing, corrupt zip, password-protected, `.xls`/`.xlsb`, too large, …) | Not yet applicable in the extension. Fixtures for each input exist; the sample-repo script reports a missing git |
| 2. `withProgress`, cancellable, no partial files | Not yet applicable |
| 3. `CustomEditorProvider`, Ctrl+S saves a draft | Not yet applicable (phase 4) |
| 3. Untrusted and virtual workspaces declared unsupported with reasons; `extensionKind: workspace` | Met |
| 3. Lazy activation; dispose everything | Met (integration test asserts inactive until used; all disposables in `context.subscriptions`) |
| 3. Multi-root, several repositories, Remote SSH, WSL, dev containers | Not yet applicable (workspace extension kind in place) |
| 3. `vscode.l10n`; keyboard, screen reader, high contrast | Met for strings; UI not yet applicable |
| 4. No telemetry or network calls | Met |
| 4. `LogOutputChannel`; never log cell values or formulas | Met (unknown error messages withheld; tested) |
| 4. Backups and drafts in extension storage; restore and purge commands | Not yet applicable |
| 5. Failure injection and cancel-path tests | Not yet applicable (inputs prepared) |
| 5. 90% branch coverage for `engine` and `ooxml` | Gate configured; not yet applicable |
| 5. CI on Windows, macOS, Linux | Not met: workflow written but not yet run |
| 5. `npm audit` without high or critical; third-party license list | Audit met; license list not yet (phase 6) |
| 5. `.vsix` without secrets, source maps, fixtures or dev files | Met (checked package listing) |
| 5. README, CHANGELOG, known limitations, troubleshooting, RELEASE-CHECKLIST | Not yet applicable (development README only) |

### Next step

Phase 2: the diff and merge engine in `src/engine`. Pure TypeScript covering sheet, column and row alignment,
multiple independent hunks per sheet, `autoMergeOneSided`, the four resolutions and Revert. Acceptance scenarios
1–3 and every edge case run as unit tests built on the generated fixtures.

## Requirement changes after phase 1 (2026-12-16)

The user approved these changes to `spec.md`, `SKILL.md`, `production-standards.md`, the build prompt,
`docs/ARCHITECTURE.md` and the mockup. Phase 1 stays **Done** and does not need to be re-run: none of its
deliverables change meaning.

- **Several hunks per sheet.** Each run of differing rows separated by an unchanged row is its own hunk, with its
  own four actions. Overlapping or touching changes from both sides form one hunk.
- **`excelMerge.autoMergeOneSided`, default `false`.** One-sided hunks need a user choice unless the setting is on.
  When it is on, they are auto-merged but stay listed and changeable.
- **The four actions are defined for every hunk kind.** A side that did not touch a range contributes the base rows.
  Accept Combination on modified rows warns about duplicates.
- **Names.** Accept Both became **Accept Combination**, and Complete Merge became **Accept Merge**.
- **Merge window rebuilt from the user's reference screenshot.**
  - Chrome (revised the same day, at the user's request, to match the original mockup's compact look):
    - a title bar with the unresolved count, ↑ Previous, ↓ Next, Undo, Redo and Accept Merge, plus a ⋯ menu for
      Open in Excel (read-only temporary copy of Incoming, Current or Result preview), Refresh and Theme;
    - a sheet bar with "Name (n)" tabs, "Show only changed rows", and the Apply to sheet ▾ and Apply to workbook ▾
      menus.
  - Pane headers carry buttons for the selected conflict, and every hunk has a conflict bar with Revert.
  - Folded unchanged rows, Excel column letters, striped result placeholders, and a legend footer.
  - Colours: Incoming blue, Current green, Same on both lavender, Conflict amber.
- **Theme.** `excelMerge.theme` = `auto` (default, follows VS Code) | `light` | `dark`. High contrast always wins.
  The mockup's tokens pass WCAG AA in light, dark and high contrast; the lowest ratio is 4.80.
- **Mockup.**
  - Replaced by a self-contained HTML page with Light, Dark and High Contrast frames, plus a component-states sheet.
  - Content: the `sales-report.xlsx` fixture's Customers sheet (4 hunks), and the Orders acceptance values that
    `test/unit/fixtures/scenarios.test.ts` checks. The original is in git history (staged before the change).

Follow-ups for later phases (no phase 1 code changes):

- Phase 2: add the Scenario 2 multi-hunk fixture to the existing generator. The `three-sheets` scenario
  description in `test/fixtures/generator/scenarios.ts` says "one-sided edits that auto-merge". With the new default
  they are unresolved hunks, so update the wording.
- Phase 4: contribute `excelMerge.autoMergeOneSided` and `excelMerge.theme`. Use "Accept Merge" in UI strings. The
  error-boundary test label `'Complete Merge'` in `test/unit/host/errorBoundary.test.ts` is an arbitrary operation
  name and can be renamed then.
