# Progress

| Phase | Deliverable | Status |
| --- | --- | --- |
| 1 | Scaffold, npm scripts, `docs/ARCHITECTURE.md`, fixture generator | **Done** (2026-12-16) |
| 2 | Diff and merge engine | **Done** (2026-12-16) |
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
  they are unresolved hunks, so update the wording. **Done in phase 2.**
- Phase 4: contribute `excelMerge.autoMergeOneSided` and `excelMerge.theme`. Use "Accept Merge" in UI strings. The
  error-boundary test label `'Complete Merge'` in `test/unit/host/errorBoundary.test.ts` is an arbitrary operation
  name and can be renamed then.

## Phase 2: diff and merge engine

### What was done

- **Engine** (`src/engine`, pure TypeScript; imports only `src/shared`, enforced by ESLint):
  - `model.ts`: the input model (workbook → sheets → dense rows of typed cells with A1 formula and style fingerprint).
  - `formula.ts`: A1 ↔ relative R1C1 conversion and `moveFormula`. It handles absolute and relative references,
    ranges, whole rows and columns, quoted sheet names, strings, structured references, external workbook indexes
    and error literals, and turns references that fall off the sheet into `#REF!`. Nothing is evaluated.
  - `sequenceDiff.ts`: histogram diff with an edit-budgeted Myers fallback, plus an interner.
  - `columns.ts`: column matching (positional for equal widths, header LCS otherwise), unified column order and
    moved-column detection.
  - `rows.ts`: per-side row alignment (anchors, change regions, modified-row links by key or by similarity).
  - `diff.ts`: `diffWorkbook`, covering sheet matching, sheet, column and file conflicts, row hunks, classification,
    segments, blockers and `fillerRows`.
  - `session.ts`: `createSession` (with `autoMergeOneSided`), `resolve`, `applyToScope`, `revert`, `reset`,
    `undo`/`redo`, `adjacentConflict`, `previewResolution`, `acceptMergeCheck` and `buildResult`.
  - `result.ts`: the merged workbook as references into the three versions, with placeholders or current rows for
    unresolved hunks.
- **Typed errors:** `EMR0100` (versions git cannot produce) and `EMR0101` (unknown conflict) in `src/shared/errors.ts`.
- **Fixture generator:** scenarios `multi-hunk` (Scenario 2), `multi-hunk-overlap` and `multi-hunk-insert` (its
  variants), all in the sample repositories. The `three-sheets` description now matches the new default. The
  test-only reader (`readback.ts`) records shared-formula masters so tests can expand followers.
- **Tests** (134 new, in `test/unit/engine`; the generated fixture bytes are read through the test-only reader,
  as agreed):
  - `acceptance.test.ts`: Scenario 1 (all four choices: counts and order). Scenario 2 (every row of its table,
    Accept Merge disabled until the last hunk, no hunk changes another, both variants with per-side row numbers,
    segments and filler rows). Scenario 3 (7 hunks with the specified kinds; 1, 2 and 1 with auto-merge).
  - `edgeCases.test.ts`: same cell, delete versus edit, renamed, added and deleted sheets, inserted column, duplicate
    rows, add/add, modify/delete, the chart, pivot and macro workbook, and 50,000 rows. Accepting one side
    everywhere reproduces that side for every fixture.
  - `session.test.ts`: history, revert, reset, scope actions, navigation, previews, key column, styles, column and
    sheet conflict rules, file-level conflicts and invalid input.
  - `formula.test.ts` and `sequenceDiff.test.ts`, including Myers optimality against a dynamic-programming LCS.

### Evidence (all run on 2026-12-16, Windows, Node 24.18)

| Check | Result |
| --- | --- |
| `npm run build` | pass |
| `npm run lint` | pass, 0 problems |
| `npm test` | 11 files, 245 tests pass; coverage gate met |
| Branch coverage `src/engine` | 93.45% (statements 99.05%) |
| `npm run test:integration` (VS Code 1.150.0) | 3 passing |
| `npm run fixtures` | 14 scenarios and 8 invalid inputs written |
| `npm run sample-repo -- --all` | four repositories; the three new workbooks conflicted with stages 1,2,3 in every mode |
| `scripts/verify-fixtures-excel.ps1` | 40 of 40 workbooks open in Excel without repair and match the manifest |
| 50,000-row diff | 0.6 s for three versions (test budget 10 s); 74 hunks, all accounted for in the test |
| `npm audit --audit-level=high` | pass (the same 4 moderate dev-tool findings as phase 1) |

### Decisions

Confirmed by the user before coding:

- Engine tests read the generated fixture files through the test-only reader. The production reader comes with
  the writer in phase 3.
- Column conflicts with the four actions (see the clarifications added to `spec.md`).
- Rows identical on both sides inside a hunk appear once under Combination.
- Formula cells compare the formula only.
- Scenario 3's "1, 2 and 1" are per-sheet counts.

Made during implementation, recorded in `docs/ARCHITECTURE.md` section 4:

- **Identical changes still form hunks.** A change both sides made identically is a hunk flagged `identical` and is
  never auto-merged. This is conservative: nothing changes without a visible decision.
- **Column matching** is positional for equal widths, so an edited header is a row change. Otherwise columns match
  by header (trimmed, case-insensitive, order-preserving). A column moved by a side blocks Accept Merge.
- **Modified-row pairing** without a key: at least half of the non-empty compared cells are equal, looking up to
  50 rows ahead. With a key column, rows pair by key.
- **Modify/delete** is a single file-level conflict. Keeping the file keeps the other side's workbook unchanged.
- **Sheet matching** uses ID and name, then name, then ID. The order is current's, with incoming-only sheets after
  their incoming neighbour.
- **Rename and Combination:** for a renamed sheet, Combination takes the name of the side that comes first.
- **Navigation** wraps at the ends. Operations that change nothing add no undo entry.
- **No new dependencies.**

### Known limits

- The engine is not wired into the extension yet. The production OOXML reader, worker thread and UI come in
  phases 3–4.
- Result cells are source cells verbatim. Re-targeting formula references for moved rows or a changed column
  layout is the writer's job (phase 3, using `moveFormula` and the column mapping).
- Rendered pivot-table cells show up as row hunks when the source data differs (rich-features `Pivot` sheet).
  Phase 3 must recognise pivot ranges from the workbook parts and exclude or block them.
- Relative R1C1 comparison means a formula whose row moved, and that refers to fixed rows elsewhere (for example a
  total row under inserted rows), shows as changed. That is a visible false positive, never a silent loss.
- Rows reordered by a side show as deleted and added; moved columns are blocked rather than merged.
- Myers is capped at 1,000 edits per region without anchors. Beyond that the region is reported as replaced.
  This is coarse but loses nothing.
- Modify/delete exposes no per-sheet diff, only the file-level choice. Phase 4 can show the kept workbook read-only.

### Production standards check (phase 2)

| Standard | Status |
| --- | --- |
| 1. Confirmations and feedback | Not yet applicable (no UI). `previewResolution` supplies the counts the modal details need: rows kept and discarded, duplicated rows, duplicate keys, columns and sheets |
| 2. Typed errors with stable codes; no silent catches | Met for the engine (`EMR0100`, `EMR0101`; the engine has no catch blocks) |
| 2. A failed operation leaves the session as it was | Met: every operation returns a new immutable session, and invalid ids throw before any change (tested) |
| 2. Failure cases (git, corrupt zip, …), `withProgress` | Not yet applicable (phases 3–5) |
| 3. VS Code behaviour, l10n, accessibility | Not yet applicable. The engine returns codes and data, never user text, so the host can localise |
| 4. No telemetry or network calls; never log cell values | Met: the engine does no I/O and no logging. Blocker header and sheet names are for display only |
| 5. Tests for failure and cancel paths | Partly: invalid input and unknown-conflict paths tested. Cancel paths need the UI (phase 4) |
| 5. At least 90% branch coverage for `engine` and `ooxml` | Met for `engine` (93.45%, gate enforced). `ooxml` not yet applicable |
| 5. CI on Windows, macOS, Linux | Not met: workflow written but not run (no remote yet) |
| 5. `npm audit` without high or critical | Met |
| 5. `.vsix` contents | Unchanged from phase 1 (the engine is not imported by the extension yet) |
| 5. README, CHANGELOG, … | Not yet applicable; the README status line was updated |

### Next step

Phase 3: the workbook writer in `src/ooxml`.

- A secure reader (zip limits, no XML entities) that produces the engine model, including shared-formula
  expansion, style fingerprints and pivot or table ranges.
- A patch-based writer that applies `buildResult` to the current file and re-targets formula references.
- Round-trip tests showing that charts, pivot tables, macros and styles survive.