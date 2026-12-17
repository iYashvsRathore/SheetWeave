# Progress

| Phase | Deliverable | Status |
| --- | --- | --- |
| 1 | Scaffold, npm scripts, `docs/ARCHITECTURE.md`, fixture generator | **Done** (2026-12-16) |
| 2 | Diff and merge engine | **Done** (2026-12-16) |
| 3 | Workbook writer | **Done** (2026-12-17) |
| 4 | Merge window | **Done** (2026-12-17) |
| 5 | Git integration and packaging | **Done** (2026-12-17) |
| 6 | Release hardening | **Done, with open gaps** (2026-12-17): see docs/RELEASE-CHECKLIST.md section 6 |

## Phase 1: scaffold and fixtures

### What was done

- **Scaffold.** `package.json` with pinned dev dependencies, strict `tsconfig.json`, esbuild bundling
  (`esbuild.mjs`), ESLint flat config (`typescript-eslint` strict type-checked), Vitest with v8 coverage, and
  an `@vscode/test-electron` + mocha integration runner. npm scripts: `build`, `lint`, `test`,
  `test:integration`, `package`, plus `fixtures` and `sample-repo`.
- **Manifest.** Lazy activation (no activation events; contributed commands activate on use),
  `extensionKind: ["workspace"]`, untrusted and virtual workspaces declared unsupported with reasons,
  localised strings in `package.nls.json` and `l10n/bundle.l10n.json`.
- **Extension.** `src/extension.ts` creates a `LogOutputChannel` and registers **SheetWeave: Show Log**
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
  - scenarios: acceptance (100 ? 120 / 110 rows, using the mockup's values), three conflicting sheets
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
| `npm run test:integration` (VS Code 1.150.0) | 3 passing: installed and inactive until needed, activates and registers `sheetWeave.showLog`, command runs |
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
- **The mockup** is `docs/SheetWeave â€” Merge Window Mockup.html` (no `docs/mockup.png`). Its layout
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
| 1. Modal confirmations named after the action, `sheetWeave.confirmHunkActions` | Not yet applicable (no consequential actions yet) |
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
- **`sheetWeave.autoMergeOneSided`, default `false`.** One-sided hunks need a user choice unless the setting is on.
  When it is on, they are auto-merged but stay listed and changeable.
- **The four actions are defined for every hunk kind.** A side that did not touch a range contributes the base rows.
  Accept Combination on modified rows warns about duplicates.
- **Names.** Accept Both became **Accept Combination**, and Complete Merge became **Accept Merge**.
- **Merge window rebuilt from the user's reference screenshot.**
  - Chrome (revised the same day, at the user's request, to match the original mockup's compact look):
    - a title bar with the unresolved count, ? Previous, ? Next, Undo, Redo and Accept Merge, plus a ? menu for
      Open in Excel (read-only temporary copy of Incoming, Current or Result preview), Refresh and Theme;
    - a sheet bar with "Name (n)" tabs, "Show only changed rows", and the Apply to sheet ? and Apply to workbook ?
      menus.
  - Pane headers carry buttons for the selected conflict, and every hunk has a conflict bar with Revert.
  - Folded unchanged rows, Excel column letters, striped result placeholders, and a legend footer.
  - Colours: Incoming blue, Current green, Same on both lavender, Conflict amber.
- **Theme.** `sheetWeave.theme` = `auto` (default, follows VS Code) | `light` | `dark`. High contrast always wins.
  The mockup's tokens pass WCAG AA in light, dark and high contrast; the lowest ratio is 4.80.
- **Mockup.**
  - Replaced by a self-contained HTML page with Light, Dark and High Contrast frames, plus a component-states sheet.
  - Content: the `sales-report.xlsx` fixture's Customers sheet (4 hunks), and the Orders acceptance values that
    `test/unit/fixtures/scenarios.test.ts` checks. The original is in git history (staged before the change).

Follow-ups for later phases (no phase 1 code changes):

- Phase 2: add the Scenario 2 multi-hunk fixture to the existing generator. The `three-sheets` scenario
  description in `test/fixtures/generator/scenarios.ts` says "one-sided edits that auto-merge". With the new default
  they are unresolved hunks, so update the wording. **Done in phase 2.**
- Phase 4: contribute `sheetWeave.autoMergeOneSided` and `sheetWeave.theme`. Use "Accept Merge" in UI strings. The
  error-boundary test label `'Complete Merge'` in `test/unit/host/errorBoundary.test.ts` is an arbitrary operation
  name and can be renamed then.

## Phase 2: diff and merge engine

### What was done

- **Engine** (`src/engine`, pure TypeScript; imports only `src/shared`, enforced by ESLint):
  - `model.ts`: the input model (workbook ? sheets ? dense rows of typed cells with A1 formula and style fingerprint).
  - `formula.ts`: A1 ? relative R1C1 conversion and `moveFormula`. It handles absolute and relative references,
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
## Phase 3: workbook reader and writer

### What was done

- **Secure reading** (`src/ooxml`):
  - `detect` tells encrypted, `.xls`, `.xlsb` and non-workbook files apart, each with its own error code.
  - `zip` reads the central directory and inflates on demand, enforcing entry count, entry size, total size and
    compression ratio while inflating, and verifying CRCs. It writes archives that copy untouched entries' compressed
    bytes.
  - `xml` is a strict tokenizer and DOM. It rejects DOCTYPE and entities and keeps prefixes and attribute order.
  - `package` handles content types and relationships, plus part edits.
  - `styles` builds style fingerprints and imports styles; `sharedStrings` merges shared strings.
  - `reader` produces the engine model plus source records. Pivot output is excluded from the model, shared formulas
    are expanded, and array and data-table members are marked.
- **Writer:**
  - `layout`: per-version row and column maps into the result, with Excel range semantics.
  - `references`: formula, reference and `sqref` re-targeting, with sheet renames.
  - `writer`: patches only affected parts and copies everything else byte for byte.
  - `parts`: copies incoming-only sheets with their part graph, and removes deleted sheets with their parts.
  - `changes`: detects incoming changes outside the cell data.
  - `issues`: blocker codes.
  - `writeMergedWorkbook(sources, session, mode)` takes the session itself, so unresolved column and sheet
    conflicts (which have no placeholder rows) are refused too. `preview` mode exists for Open in Excel.
  - `calcChain.xml` is removed, `fullCalcOnLoad="1"` is set, and changed pivot caches get `refreshOnLoad="1"`.
- **Validation and saving:**
  - `validate` reopens the output and checks the package, XML, sheets and every cell's value, formula and style.
  - `save` follows the spec's pipeline: lock-file check, changed-on-disk check, backup, temporary file, read back,
    validate, rename. It takes an injectable file system so failures can be injected in tests.
- **Engine:**
  - The formula scanner now reports typed tokens: areas, sheet prefixes, external and 3D references, names and
    structured references.
  - `SheetResult.cellSource` tells the writer which version supplies each cell.
- **Errors:** codes `EMR0200`–`EMR0208` (reading), `EMR0300`–`EMR0301` (writing) and `EMR0400`–`EMR0405`
  (saving).
- **Fixture generator:**
  - extended styles (an incoming-only cell format), notes with VML shapes, and external hyperlinks;
  - the `layout-shift` scenario: incoming inserts highlighted rows inside the ranges of a SUM, conditional format,
    validation, chart, defined name, merged cells, a note and a hyperlink.
  - The test reader now skips external relationships in its package check.
- **Scripts:** `npm run merged` writes every fixture's merge result for each action. `verify-merged-excel.ps1`
  opens them in Excel and compares every cell and the moved objects.
- **Tests:** 211 in `test/unit/ooxml`, covering:
  - round trips;
  - re-targeting checked with the independent reader;
  - every blocker code;
  - every detector category, including when it must stay silent;
  - every invalid input;
  - save failure injection and cancel paths;
  - validator negatives.

### Evidence (all run on 2026-12-17, Windows, Node 24.18)

| Check | Result |
| --- | --- |
| `npm run build` | pass |
| `npm run lint` | pass, 0 problems |
| `npm test` | 22 files, 459 tests pass; coverage gate met |
| Branch coverage | `src/engine` 92.09%, `src/ooxml` 90.33% |
| `npm run test:integration` (VS Code 1.150.0) | 3 passing |
| `npm run fixtures`, `npm run sample-repo -- --all` | 15 scenarios; `layout-shift.xlsx` conflicted with stages 1,2,3 in every mode |
| `scripts/verify-fixtures-excel.ps1` | 43 of 43 fixture workbooks open in Excel without repair |
| `npm run merged` | 52 merged workbooks (13 scenarios × 4 actions), all validated, 0 blocked |
| `scripts/verify-merged-excel.ps1` | 52 of 52 open in Excel without repair. Every cell value and formula matches. VBA is kept. For `layout-shift`, the name, conditional format, validation, note, hyperlink, chart series and merged cells moved and the SUM total recalculated |
| Negative control for the merged check | one cell changed in a copy of a merged file: reported as FAIL (`Budget!D5 differs`) |
| Round trip of `rich-features.xlsm`, all four actions | chart, drawing, pivot table, pivot records, table, styles, VBA and untouched sheets byte-identical (compressed bytes); `calcChain` removed; formulas explicit; cells keep their number formats |
| Reading 50,000 rows | about 0.8 s per version (the test-only reader takes about 9 s) |
| `npm audit --audit-level=high` | pass (the same 4 moderate dev-tool findings) |
| `npm run package` | unchanged `.vsix` (8 files); the extension does not use `src/ooxml` yet |

### Decisions

Confirmed by the user before coding:

- XML: a strict tokenizer written for this project, with no new dependency.
- Incoming changes outside the cell data: block on all of them.
- Notes: current's notes move with their rows. Block when a kept row from incoming carries a note, a noted row is
  removed, or threaded comments would move.
- A formula referring to a removed cell blocks.
- The save pipeline is built in phase 3; `git add` stays in phase 5.

Made during implementation, recorded in `spec.md` and `docs/ARCHITECTURE.md` section 6:

- **Volatile state is ignored by the detector:** selection, active cell, scroll, selected tab, window size, calc
  version, document properties, thumbnail. Excel rewrites these on every save, so blocking on them would block
  almost every merge.
- **Comparisons happen in base coordinates.** A conditional format, filter or chart range that only grew over rows
  incoming inserted is not a change.
- **Range semantics follow Excel.** Insertions inside a range expand it, and removed end rows shrink it. A single
  cell or a range whose cells are all removed blocks.
- **Pivot tables:** output cells are excluded from the engine model. A sheet with a pivot table can be rewritten
  when the pivot area moves as a block (its location is updated); otherwise the merge blocks. Pivot tables on
  added or deleted sheets block.
- **Sheets only incoming has are copied whole:**
  - their parts are copied with new names, table ids and VML shape blocks are renumbered, and local names are
    re-indexed;
  - a table name already in use blocks.
- **`fflate` became a runtime dependency** (MIT, already in use since phase 1, bundled by esbuild).
- **Timing budgets in tests were relaxed for loaded machines.** During this phase the development machine was at
  about 83% CPU from other applications. The 50,000-row diff measured 0.6 s idle and 6.9 s loaded, so the budgets
  are now 20 s (diff) and 15 s (100,000-row alignment). The large test now reads through the production reader.

### Known limits

- `src/ooxml` is not wired into the extension yet (phase 4 for preview and Open in Excel, phase 5 for Accept
  Merge and `git add`). The worker thread arrives with the host in phase 4.
- **Blocked, not merged:**
  - threaded comments on sheets whose rows move;
  - notes and hyperlinks on rows taken from incoming;
  - controls, OLE objects, scenarios and consolidation ranges on sheets whose rows move;
  - pivot tables on added or deleted sheets;
  - external and 3D references copied from incoming;
  - dynamic-array or rich-value cell metadata from incoming.
- **Incoming changes outside the cell data always block.** For example, incoming widening a column means resolving
  in Excel. That is the chosen policy, but it will block real merges.
- **Style-only edits** are not conflicts (spec default), so incoming's style-only edits to cells kept from current
  are not merged.
- **Rename noise:** a sheet renamed on one side changes the text of formulas that refer to it, so those cells show
  as conflicts. The writer re-targets whichever version is chosen, so the result is correct, but the user sees
  extra conflicts.
- **Cached values:** values of formulas and charts in the written file are the source's cached values until Excel
  recalculates on load (`fullCalcOnLoad`).
- `docProps/app.xml` (sheet titles) is not updated when sheets are added, removed or renamed; Excel rewrites it
  on save.
- Strict Open XML, ZIP64 and workbooks over 4 GiB are refused with a message.

### Production standards check (phase 3)

| Standard | Status |
| --- | --- |
| 1. Confirmations and feedback | Not yet applicable (no UI). Blockers name sheet, cell, part or name for the messages phase 4 will show |
| 2. One error boundary; typed errors with stable codes | Met for `src/ooxml` (`EMR0200`–`EMR0405`, each with file-changed flag and next step; no silent catches) |
| 2. Failure cases: corrupt zip, password-protected, `.xls`/`.xlsb`, too large, file open in Excel, read-only or no permission, disk full, file changed on disk | Met at the library level, each tested. Git, LFS, merge aborted, worker or webview crash: not yet applicable (phases 4–5) |
| 2. A failed operation leaves files unchanged; cancel leaves no partial files | Met for saving (temporary file removed on every failure and on cancel; original untouched, tested) |
| 2. `withProgress` | Not yet applicable (host, phase 4) |
| 3. VS Code behaviour | Not yet applicable |
| 4. No telemetry or network calls; never log cell values | Met: `src/ooxml` does no network I/O. Messages and blockers contain structure only (sheet, cell reference, part, name), never values or formulas |
| 4. Backups in extension storage; restore and purge commands | Partly: the save pipeline writes the backup to a folder the host supplies. Restore and purge commands come with the host (phase 5) |
| 5. Failure injection for every section 2 case; cancel paths | Met for the file and save cases listed above. Confirmation cancel paths need the UI |
| 5. At least 90% branch coverage for `engine` and `ooxml` | Met: 92.09% and 90.33%, gate enforced |
| 5. CI on Windows, macOS, Linux | Not met: workflow written but not run (no remote yet) |
| 5. `npm audit` without high or critical; license list | Audit met. License list in phase 6 (runtime dependency: `fflate`, MIT) |
| 5. `.vsix` contents | Met (unchanged, 8 files) |

### Next step

Phase 4: the merge window.

- A `CustomEditorProvider` and React webview with the virtualised grid from the mockup.
- The four actions per hunk, Apply to sheet and Apply to workbook, Revert, Previous/Next, confirmations,
  undo/redo, and the ? menu.
- Open in Excel uses `writeMergedWorkbook(..., 'preview')`.
- The engine and reader run in a worker thread.

## Phase 4: merge window

### What was done

- **Host** (`src/host`, no VS Code import except `mergeEditor.ts`):
  - `mergeService.ts`: one merge session. It reads the three workbooks, runs the diff, keeps resolutions and the
    view state, and offers every operation the window needs. It also writes Open in Excel copies and the merged
    workbook (`prepareAccept` ? `commitAccept` through the phase 3 `saveWorkbook`).
  - `viewModel.ts`: builds the JSON snapshot the webview renders.
  - `rpc.ts`, `worker.ts`, `workerClient.ts`: the session runs in a worker thread. A crash rejects pending
    requests with `EMR0500`, is reported once, and the next load starts a new worker.
  - `controller.ts`: all confirmations, feedback and the busy state, behind injected adapters.
  - `mergeEditor.ts`: the `CustomEditorProvider` (dirty marker, Ctrl+S draft, hot-exit backup, revert, multiple
    editors per document), CSP with nonce, settings changes pushed live.
  - `sessionFile.ts`, `fixtureSession.ts`, `drafts.ts`, `temporaryCopies.ts`: session files, the development
    command's session writer, drafts, and the read-only Open in Excel copies.
- **Webview** (`src/webview`, React): title bar, sheet bar, two panes with conflict bars, result pane,
  structural-conflict strip, splitter, notice line, legend, the Apply and ? menus, F7 and Ctrl+Z/Y.
- **Shared:** typed host?webview messages (validated on receipt), the string catalog, new error codes
  `EMR0500`–`EMR0504`.
- **Settings:** `sheetWeave.autoMergeOneSided`, `sheetWeave.confirmHunkActions`, `sheetWeave.theme`.
- **Scripts:** `npm run l10n` (bundle generated from the catalog).
- **Build:** the default build now also bundles `dist/worker.js` and `dist/webview/main.{js,css}`.
- **Tests:** 195 new unit and component tests (654 in total, 30 files): 129 for the host (the folder holds 139 with
  the 10 existing error-boundary tests), 66 for the webview (50 component tests in jsdom, 16 for helpers, state
  and colour contrast), plus 6 new integration tests in real VS Code (9 in total).

### Evidence (all run on 2026-12-17, Windows, Node 24.18)

| Check | Result |
| --- | --- |
| `npm run build` | pass (type-checks root, webview, webview tests and integration tests) |
| `npm run lint` | pass, 0 problems |
| `npm test` | 30 files, 654 tests pass |
| Branch coverage | `src/engine` 92.10%, `src/ooxml` 90.39% (gate 90% met); `src/host` 86.97%, `src/webview` 95.13%, `src/shared` 97.01% (not gated) |
| `npm run test:integration` (VS Code 1.150.0) | 9 passing: opens a session file in the custom editor over the real worker thread (7 conflicts), dirty marker, draft saved and restored after closing and reopening, Accept Merge refused with conflicts left and nothing written, invalid session file opens no document |
| Open in Excel copies | 26 result previews (13 scenarios, with all conflicts unresolved and with one resolved) written by `MergeService.openCopy`; all 26 open in Excel with macros disabled |
| Screenshots | The built webview rendered in a browser against the `three-sheets` Customers snapshot in light, dark and high-contrast frames (the window of the mockup: 6 unresolved, Customers (3), conflict 2 selected, conflict 1 resolved). Colours follow the body class, bars, filler rows, folds, result placeholders and legend match the mockup. The throw-away harness is not kept |
| Colour contrast | every diff background against body text, and amber/blue/green accent text against its row, is at least 4.5:1 in the light, dark, high-contrast and high-contrast-light palettes (test reads `styles.css`) |
| `npm audit --audit-level=high` | pass (the same 4 moderate dev-tool findings) |
| `npm run package` | `.vsix` with 9 files (146.79 KB): `dist/extension.js`, `dist/worker.js`, `dist/webview/main.js` and `main.css`, manifest, nls, l10n, readme, license. No source maps, sources or fixtures |
| 50,000-row fixture in the window | load in the worker (3 workbooks read and diffed): 6.8 s with the machine at about 23% CPU; folded snapshot 22 ms (240 KB, 74 conflicts); resolve plus snapshot 98 ms. See the known limit on unfolding |

### Decisions

Confirmed by the user before coding:

- **React** (`react`, `react-dom` 19.3.1, MIT) for the webview.
- **Own windowing code** for the virtualised grid; no new dependency.
- **`jsdom` and `@testing-library/react`** (MIT, dev only) for component tests.
- **Entry against fixtures:** a custom editor for merge session files (`*.sheetweave.json`), plus a development
  command that writes one for a fixture scenario. Phase 5 feeds the same document from git.

Made during implementation (not in the spec; change them if you disagree):

- **Reset sheet… and Reset all…** are the last items of the Apply to sheet and Apply to workbook menus. The spec
  lists reset but not where it lives.
- **Structural conflicts** (file, sheet, column) have no frame in the mockup. They appear as bars with the four
  full action names in a strip above the panes, with a pressed state and Revert.
- **Accept Merge writes to the session file's `output`**, never over a fixture. It runs the phase 3 pipeline
  (lock check, changed-on-disk check, backup, temporary file, validation, rename). It does not run `git add`;
  that and keeping or deleting the file for a modify/delete conflict are phase 5. Accept Merge for a file-level
  conflict says so and writes nothing.
- **Order for Accept Merge:** the merged workbook is built in memory first, so blockers (for example an incoming
  change outside the cell data) are reported before any confirmation. Any later change to the session discards
  that prepared result, so a stale workbook can never be written.
- **Selection after an action:** the next unresolved conflict (across sheets) is selected and its first button
  focused. Previous and Next walk all conflicts, resolved or not, and wrap.
- **Undo and Redo are the window's own** (buttons, Ctrl+Z/Y, Cmd on macOS, and the notice's Undo link), over the
  engine's history. The document uses VS Code's content-change event (dirty marker only), so VS Code's edit
  stack does not compete.
- **Draft content:** conflict ids and actions, plus a fingerprint of the three workbooks. No cell values.
- **Pane row counts** show every row of the version, header row included.
- **Strings:** one catalog (`shared/strings.ts`) feeds both the host and the webview, and the l10n bundle is
  generated from it.
- **Windows-only fact checked:** `fs.rm` removes a read-only (0o444) Open in Excel copy.

### Known limits

- **Unfolding a very large sheet is heavy.** With "Show only changed rows" off, a 50,000-row sheet sends all its
  rows (about 27 MB, 0.4 s to build) with every snapshot, and the result pane does the same. Keep the option on
  for large sheets. A delta protocol (send pane lines once, results as changes) is the fix; it is not built.
- **Loading is not instant:** about 7 s for three 50,000-row workbooks. It runs in the worker, with a progress
  notification, so the editor stays responsive, but there is no cancel for the load.
- **Open in Excel in Remote SSH, WSL and dev containers** writes the copy on the remote machine, and
  `openExternal` opens it where the UI runs, so the file is not found there. Not handled yet (phase 6).
- **Not exercised in a real webview:** clicking the buttons in VS Code itself. The component tests drive the
  same React code in jsdom, the integration tests drive the host through the controller, and the page was
  rendered and inspected in a browser. `openExternal` was not run (it would launch Excel); the files it opens
  were.
- **The webview does not reflow below about 1000 px**: bars wrap rather than shrink.
- **`sheetWeave.autoMergeOneSided` takes effect when a window is opened or refreshed**, not live.
- **Modify/delete and add/add through the window:** the window shows them, but keeping or deleting the file is
  phase 5.
- **A draft stores no undo history**, so Undo after reopening starts from the restored state.
- **The development command ships in the `.vsix`** but is hidden from the Command Palette outside development
  mode, and reports that the fixtures are missing if run.
- Only Windows was run. The CI workflow for macOS and Linux still has not run (no remote).

### Production standards check (phase 4)

| Standard | Status |
| --- | --- |
| 1. Confirmations: single hunk (setting and "don't ask again"), duplicate rows and keys, Apply to sheet/workbook, Reset, Refresh, Accept Merge with per-sheet summary, Open in Excel picker; action-named buttons; Cancel changes nothing | Met, each with a test of the prompt text, the button and the cancel path |
| 1. Feedback for every action, no stacked toasts | Met: notice line (live region) plus one status bar message that replaces the last; Accept Merge and Open in Excel add one information message |
| 1. Close with unsaved resolutions; restore backup, overwrite, delete draft | Close prompt: met (VS Code's own, which offers save draft, discard and cancel). Restore and purge commands for backups and drafts: not met, phase 5 |
| 2. One error boundary; typed errors with stable codes; Retry and Show Log | Met for every message handler and the development command. New codes `EMR0500`–`EMR0504` |
| 2. Worker or webview crash | Worker: met (injected crash, pending calls rejected, reported once, new worker on next load). Webview crash: the webview is stateless and asks for the snapshot again when it becomes visible; there is no crash event to react to |
| 2. Failed operation leaves files and session as they were; `withProgress` and cancel | Met: refresh failure keeps the session, Accept Merge is cancellable with no partial file (tested), loads show progress |
| 2. Git missing, git disabled, not a repository, LFS, merge aborted or index changed | Not yet applicable (phase 5) |
| 3. `CustomEditorProvider`, dirty marker, Ctrl+S draft, hot exit | Met for dirty, save and restore (integration test). The hot-exit backup writes the same draft but was not exercised |
| 3. Untrusted and virtual workspaces declared unsupported, `extensionKind` workspace, lazy activation, disposal | Met (unchanged from phase 1; custom editor and commands activate on use; worker, listeners and temporary copies are disposed with the document) |
| 3. Multi-root, several repositories, Remote SSH, WSL, dev containers | Partly: the editor is per document and multi-root safe; Open in Excel in remote windows is a known limit |
| 3. `vscode.l10n`, keyboard, screen readers, high contrast | Met for strings (catalog, bundle test). Keyboard: every control is a button, menu or separator reachable by Tab, plus F7 and Ctrl+Z/Y. Screen readers: roles, labels, live region, text markers `+` and `~`. High contrast: own palette, always wins. Not tested with a real screen reader |
| 4. No telemetry or network; no values in logs; backups, drafts and copies in extension storage; copies deleted at session end | Met. Draft contents and error messages are checked for values. Restore and purge commands for backups: phase 5 |
| 5. Failure injection and cancel paths | Met for everything in this phase (worker crash, unreadable inputs, unreadable or damaged draft, copy that cannot be written, file changed on disk, cancel during save, cancel at every prompt) |
| 5. 90% branch coverage for `engine` and `ooxml` | Met: 92.10% and 90.39% |
| 5. CI on Windows, macOS and Linux | Not met: workflow written, not run |
| 5. `npm audit`; licence list | Audit met. Licence list in phase 6 (runtime: `fflate` MIT, `react` MIT, `react-dom` MIT) |
| 5. `.vsix` contents | Met (9 files, no maps, sources or fixtures) |

### Next step

Phase 5: git integration and packaging.

- Find conflicted workbooks through the `vscode.git` API, add the **Resolve Excel Conflict** command to Source
  Control, Explorer and the Command Palette, and read the three stages with `git cat-file --filters`.
- Open the merge window from those stages (the document and controller already take their inputs from a reader),
  with real branch or commit names for merge, rebase, cherry-pick and stash pop.
- Run `git add` after Accept Merge (`ControllerDeps.afterAccept` is the hook), handle add/add and modify/delete,
  and add the restore and purge commands for backups and drafts.
- Produce the `.vsix` and the README.

## Phase 5: git integration and packaging

### What was done

- **`src/git`** (new layer, Node only): `execFile` runner; repository and path lookup; stages read as bytes with
  `git cat-file --filters`; names of both sides for merge, rebase, cherry-pick, revert and stash pop; the
  "is it still the same conflict" check; `git add` and `git rm`; listing of conflicted workbooks. Typed errors
  `EMR0600`–`EMR0608`.
- **Host:**
  - `SessionSource` abstraction with `GitSource` and the session-file source, so one window serves both.
  - **Resolve Excel Conflict** (Command Palette, Source Control merge changes, Explorer) through the built-in Git
    extension's API, with a quick pick when no file is given.
  - Accept Merge now verifies the index, writes, runs `git add`, and records the backup. Modify/delete conflicts
    keep one side's file or delete it (`git rm`).
  - **Restore Backup of a Merged Workbook…**, **Delete All Backups…**, **Delete All Saved Drafts…**.
  - Fix found by the integration run: VS Code's hot-exit backup path did not exist yet; the folder is now created.
- **Packaging:** user-facing `README.md` (what, requirements, how to resolve, commands, settings, privacy, known
  limitations), `CHANGELOG.md`, and the `.vsix`.
- **Tests:** 48 new unit tests (702 in total, 33 files) and 8 new integration tests (17 in total):
  - `test/unit/git`: real repositories for every operation, add/add and modify/delete, names with `[ ]` and spaces,
    staging and removal, aborted merge, changed stages, and failure injection (git missing, not a repository,
    LFS missing or pointer-only, failing `add`/`rm`, failing index reads).
  - `test/unit/host/gitSession.test.ts`: real conflicts resolved through the controller, finishing with
    `git commit --no-edit` (merge), `git rebase --continue` (rebase), cherry-pick, stash pop, add/add, and both
    modify/delete resolutions; backup outside the repository; aborted merge, Excel lock file, working file
    changed on disk, and `git add` failing all leave the file or the index as they were.
  - `test/unit/host/backups.test.ts`: list, restore, purge, lock refusal, failed restore.
  - Integration (VS Code 1.150.0, built-in Git extension enabled): the Git extension lists the conflict;
    the command opens the window with real branch names; Accept Merge writes, backs up and stages; Restore Backup;
    errors for not conflicted, `.xls`, outside a repository; disabled or missing Git extension (three ways);
    purge commands.

### Evidence (all run on 2026-12-17, Windows, Node 24.18, git 2.54, Git LFS 3.7)

| Check | Result |
| --- | --- |
| `npm run build` | pass |
| `npm run lint` | pass, 0 problems |
| `npm test` | 33 files, 702 tests pass |
| Branch coverage | `engine` 92.22%, `ooxml` 90.39% (gate met); `git` 88.54%, `host` 86.79%, `webview` 95.13%, `shared` 97.01% (not gated) |
| `npm run test:integration` | 17 passing |
| End to end with real git | merge, rebase, cherry-pick, stash pop resolved; `git commit` and `git rebase --continue` succeed afterwards; `git status` clean |
| `npm audit --audit-level=high` | pass (the same 4 moderate dev-tool findings) |
| `npm run package` | `sheetweave.vsix`, 12 files, 157 KB: `dist/extension.js`, `dist/worker.js`, `dist/webview/main.{js,css}`, manifest, nls, l10n, README, CHANGELOG, license. No source maps, sources or fixtures |

### Decisions

Made during implementation (not in the spec; change them if you disagree):

- **The window opens on the working file's URI** with `vscode.openWith`, and the editor reads the conflict from
  git. The editor is not registered as the default for `.xlsx`, so normal workbook handling is untouched.
- **Names of the sides:** stash pop shows "stash" because git keeps no label for it. A rebase shows the commit
  being applied as its short hash and subject. A merge uses the name typed in `git merge` (from `MERGE_MSG`).
- **modify/delete:** choosing the side that kept the file writes that version through the normal save pipeline
  (so it is backed up and `git add`ed); choosing the deleting side backs the file up and runs `git rm`. Neither
  needs a workbook merge.
- **Order of Accept Merge:** blockers first, then the confirmation, then the index check, then the write, then git.
  The index is checked after the confirmation because that is the last moment before the write.
- **A backup's owner is recorded in a sidecar** (`<backup>.json`, the path only), so Restore Backup knows where to
  put it back. Backups without a sidecar are not listed.
- **Restore Backup does not stage the file;** staging is the user's choice (the confirmation says so).
- **The development command and session files stay**, since they keep working and test the same window.
- **`git.path`:** the git executable is the one the Git extension uses. If the extension is disabled, a file given
  to the command still opens, using `git.path` or `git` on the PATH; listing conflicts without the file argument
  needs the extension (`EMR0601`).
- Vitest runs with at most 4 workers. With more, the git tests (many processes) and the jsdom tests starved each
  other and one worker missed its start-up deadline.

### Known limits

- **After Accept Merge the window stays open** on a file that is no longer conflicted; Refresh then says so. It is
  not closed automatically.
- **Several conflicted files:** each opens in its own window; there is no "next conflicted file" button.
- **Submodules, worktrees and repositories outside the workspace** use the same git commands but were not tested.
- **Git hooks and `core.autocrlf`:** binary files are untouched by line-ending conversion; hooks were not tested.
- **An operation git reports without state files** (for example `git checkout -m`, or an apply that is not a stash)
  is labelled "stash".
- **Not exercised:** Git LFS with a real LFS server (the LFS failures are simulated), Remote SSH, WSL and dev
  containers, macOS and Linux (CI has not run), the Source Control and Explorer menu clicks themselves (the manifest
  entries and the command are tested; a context-menu click was not).
- **`repository` is missing from `package.json`**, so `vsce` warns. The repository URL is not known.
- **The development command ships** in the `.vsix` (hidden outside development mode).
- Everything in the phase 4 known limits that is not listed above still applies (large unfolded sheets, Open in
  Excel in remote windows).

### Production standards check (phase 5)

| Standard | Status |
| --- | --- |
| 1. Confirmations: Restore backup (overwrite), delete drafts, purge backups, Accept Merge with the git step stated | Met, each modal names its action button and says what is overwritten or deleted; integration test checks the prompts |
| 1. Feedback for every action | Met (notices, status messages, information messages naming the file and the backup) |
| 2. git missing, built-in git disabled, not a repository, LFS, merge aborted or index changed | Met, each with a typed error, a next step and a test (LFS failures simulated) |
| 2. File open in Excel, read-only, disk full, file changed on disk | Met (phase 3 pipeline, now also exercised through real git sessions for the lock file and changed-on-disk cases) |
| 2. Failed operation leaves workbook, index and session as they were | Met and tested; the one exception is named: if `git add` fails after the file was written, the error says files changed and the file can be staged by hand |
| 2. Worker or webview crash | Unchanged from phase 4 |
| 3. Multi-root, several repositories | Partly: conflicts are listed across every open repository; not tested with more than one |
| 3. Remote SSH, WSL, dev containers | Not met for Open in Excel (known limit); git commands run where the extension runs, which is correct for the workspace extension kind |
| 3. Restore and purge commands for backups; delete draft | Met |
| 4. Backups and drafts outside the repository, retention documented | Met: storage folder, README states retention (until deleted) |
| 4. No telemetry or network; logs without values | Met; git stderr is never copied into messages or logs (tested) |
| 5. Failure injection for every section 2 case | Met for git; LFS simulated |
| 5. 90% branch coverage for `engine` and `ooxml` | Met: 92.22% and 90.39% |
| 5. CI on Windows, macOS, Linux | Not met: workflow written (it now runs the git tests, which need git on the runner), not run |
| 5. `npm audit`; licence list | Audit met; licence list in phase 6 |
| 5. `.vsix` without secrets, maps, fixtures or dev files; README, CHANGELOG | Met for the `.vsix`, README and CHANGELOG. Known limitations are in the README; the troubleshooting guide and `docs/RELEASE-CHECKLIST.md` are phase 6 |

### Next step

Phase 6: release hardening.

- Write `docs/RELEASE-CHECKLIST.md` with evidence for every production standard, and list the open gaps.
- Run CI on Windows, macOS and Linux, and fix what only those show.
- Produce the third-party licence list; add the troubleshooting guide.
- Decide on the gaps above: Open in Excel in remote windows, closing the window after Accept Merge, the `repository`
  field, the delta protocol for very large unfolded sheets.
## Phase 6: release hardening

### What was done

- **docs/RELEASE-CHECKLIST.md:** every production standard marked Met, Partly or Not met, with evidence (test
  file or command) and a ranked list of 13 open gaps.
- **TROUBLESHOOTING.md** (ships in the .vsix): every error code with cause and next step. A test fails if a code
  is added without documentation, or the guide names a code that does not exist.
- **THIRD-PARTY-LICENSES.md** generated by 
pm run licenses (bundled: fflate, react, react-dom, scheduler, all
  MIT; dev dependencies listed separately). Ships in the .vsix.
- **
pm run release-check** inspects the real .vsix: required files present; no source maps, sources, tests,
  fixtures, workbooks, dev files, local paths, private keys or token-looking strings. Each rule has a negative test.
- **CI** now also runs the release check and fails if the licence list is stale.
- README points to the troubleshooting guide and licences by file name.

### Evidence (2026-12-17, Windows)

| Check | Result |
| --- | --- |
| 
pm run build, 
pm run lint | pass, 0 problems |
| 
pm test | 34 files, 716 tests pass; branches engine 92.22%, ooxml 90.39% |
| 
pm run test:integration | 17 passing |
| 
pm audit --omit=dev | 0 vulnerabilities; --audit-level=high passes (4 moderate, dev-only: glob, minimatch via mocha) |
| 
pm run package and 
pm run release-check | 14 files, 161 KB; PASS |

### Decisions

- **No repository URL was invented.** Without one, vsce rejects relative README links, so the README names files in
  plain text.
- **Status is stated as not ready to ship** until the Not met and Partly items are closed or accepted.
- The release check found a defect in its own first version (escaped Windows paths in bundles were missed); fixed.

### Known limits

The 13 open gaps in docs/RELEASE-CHECKLIST.md section 6. The ones that block a client release: CI never run on
macOS or Linux, no repository URL, Open in Excel in remote windows, webview crash detection.

### Next step

Close checklist gaps 1 to 4 (they need a remote repository and your decisions), then re-run section 7 of the checklist.

## Rebrand to SheetWeave and Marketplace listing (2026-12-17)

### Done

- **Name.** Display name, package name and the `.vsix` are now **SheetWeave** (`sheetweave`, `sheetweave.vsix`,
  Marketplace id `IvsYashRathore.sheetweave`). Updated in the manifest, `package.nls.json`, README, CHANGELOG,
  TROUBLESHOOTING, ARCHITECTURE, PROGRESS, the release checklist, the build skill and spec, the mockup (renamed to
  `docs/SheetWeave â€” Merge Window Mockup.html`), the log channel, the webview title and fixture metadata.
- **Public identifiers.** Commands, settings, the custom editor and the session file suffix moved from `excelMerge.*`
  and `*.excelmerge.json` to `sheetWeave.*` and `*.sheetweave.json`, so the Command Palette category, the Settings
  UI labels and the Features tab all read "SheetWeave". Error codes (`EMRxxxx`) and internal names (the
  `ExcelMergeError` class, temp-folder prefixes) are unchanged. This is a breaking change for anyone who set
  `excelMerge.*` settings; nothing had been published.
- **Details tab.** README rewritten as the Marketplace page: summary, feature list, five screenshots, requirements,
  the resolve steps, commands, settings, privacy, known limitations, support and a trademark notice. The
  Development section moved to `docs/DEVELOPMENT.md`, which does not ship.
- **Features tab.** Generated from `contributes`. The development-only `openFixtureSession` command is no longer
  contributed (it is still registered in development builds), so it does not appear on the public page.
- **Listing metadata.** Icon (`images/icon.png`, 256 px, made from your `icon.jpg` with the corner watermark cropped
  out), gallery banner, repository, homepage, bugs URL, categories and keywords. The release check now requires the
  icon in the `.vsix`.
- **Screenshots.** Captured from the real extension in VS Code against the sample repository: merge window, Customers
  conflicts, resolved state, Source Control, dark theme. They are in `images/` and ship through GitHub, not the
  `.vsix`.

### Evidence (2026-12-17, Windows)

| Check | Result |
| --- | --- |
| `npm run typecheck`, `npm run lint` | pass, 0 problems |
| `npm test` | 666 tests pass in 33 files (run with `--hookTimeout=120000 --testTimeout=120000`). On this machine the default 10 s hook timeout fails `git.test.ts` (it builds a repository) and the `app.test.tsx` worker sometimes fails to start under load; `app.test.tsx` passes when run on its own |
| `npm run test:integration` | 17 passing |
| `npm run package`, `npm run release-check` | `sheetweave.vsix`, 15 files, 269 KB; PASS |

### Decisions

- Repository URL set to `https://github.com/iYashvsRathore/SheetWeave`. This supersedes "No repository URL was
  invented" above. README images resolve to that repository's `raw/HEAD/images/` path, so `images/` must be pushed
  before the Marketplace page shows them.
- The publisher id was later changed from `YashRathore` to `IvsYashRathore`, which now matches the `LICENSE`
  copyright line (`IvsYashRathore`).

### Next step

Push the repository, then `vsce publish` (or upload `sheetweave.vsix`) and check both tabs on the Marketplace page.

### Follow-up: edit next to an insertion split into two conflicts (2026-12-17)

Reported on a real workbook: current edited the last row (row 72, first column) and incoming left it unchanged and
appended rows below. The engine merged the two touching changes into one `both-modified` hunk, so Accept Combination
(current first) produced the edited row, then incoming's unchanged copy of it, then the appended rows.
- **Cause:** `buildHunks` in `src/engine/diff.ts` merged every pair of change regions that overlap or touch.
- **Fix:** `separateFromNeighbour` keeps a pure insertion by one side apart from an edit or deletion by the other side
  when they only touch at the edge. Same-side neighbours, insertions by both sides at the same place, and a change
  that also inserts rows at that edge still share a hunk, so `both-added` and the 50,000-row expectations are unchanged.
- **Tests:** `test/unit/engine/adjacentChanges.test.ts` (7 tests; the four that describe the bug failed before the
  fix). Covers the reported case, an insertion above an edited row, a deletion next to an insertion, auto-merge, and
  the cases that must still stay together.
- **Not changed:** two edits to neighbouring rows by different sides (for example current edits row 71, incoming edits
  row 72) are still one hunk, as in git.
- Evidence: `npm test` 673 tests pass in 34 files (with the longer timeouts noted above), integration 17 passing.

### Follow-up: more ways to start (2026-12-17)

A user who installed the `.vsix` could not find a way to start from the "binary file" screen. Added:
- **Open Withâ€¦ â†’ SheetWeave (resolve merge conflict)** for `*.xlsx` and `*.xlsm` (`sheetWeave.openWith`, priority
  `option`, so it is never the default). `src/host/openWithProvider.ts` shows a placeholder tab, runs Resolve Excel
  Conflict, then closes the placeholder. On failure it reports through the error boundary (without waiting for the
  toast to be dismissed) and reopens the file in its normal editor.
- A hover icon on conflicted files in Source Control (`inline`), a looser `when` on the right-click entry (no longer
  requires `scmProvider == git`), and a toolbar icon plus tab menu entry on open workbooks.
- Verified in a clean VS Code profile: the picker lists the entry, a conflicted workbook opens the merge window with
  no leftover tab, a non-conflicted one shows the "no merge conflict" error and reopens normally.
- Not reproduced: why the right-click entry was missing in the user's own window. In Restricted Mode (Workspace Trust)
  the commands disappear by design, because the manifest declares untrusted workspaces unsupported.