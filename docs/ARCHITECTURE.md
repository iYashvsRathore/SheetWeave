# Architecture: Excel Merge Resolver

Status: Phases 1 (scaffold) and 2 (engine) are built. The rest of this note describes the target design that
later phases implement.
Requirements come from [the specification](../.github/skills/build-excel-merge/spec.md) and
[production standards](../.github/skills/build-excel-merge/production-standards.md). The merge window
layout follows [the mockup](./Excel%20Merge%20Resolver%20—%20Merge%20Window%20Mockup.html).

## 1. Goals and non-goals

- Resolve git conflicts in `.xlsx` and `.xlsm` workbooks sheet by sheet and row by row, and write a valid workbook.
- Never silently lose workbook data. When something cannot be merged safely, block and name the sheet and cell.
- Non-goals: `.xls`, `.xlsb`, encrypted workbooks (all detected and refused with a clear message),
  executing formulas or macros, and network access of any kind.

## 2. Modules and dependency rules

```
src/
  extension.ts      activation, command registration, disposal
  host/             VS Code glue: custom editor provider, commands, notifications, error boundary
  git/              vscode.git API, index stages via `git cat-file --filters`, staging
  ooxml/            zip + XML reading, workbook model extraction, patch-based writer
  engine/           pure three-way diff and merge: sheets, columns, rows, hunks, resolutions
  webview/          React merge window (bundled separately, talks only through typed messages)
  shared/           typed errors and host↔webview message types (no VS Code imports)
```

| Layer | May import | Must not import |
| --- | --- | --- |
| `engine` | `shared` | `vscode`, `fs`, `child_process`, `worker_threads`, any other layer |
| `ooxml` | `engine` (model types), `shared` | `vscode`, `host`, `webview` |
| `git` | `shared` | `webview` |
| `host` | every layer except `webview` source | — |
| `webview` | `shared` message types | `vscode` module, Node APIs |

ESLint enforces the `engine`, `ooxml` and `shared` rules (`no-restricted-imports`) and bans `exec`/`execSync`
and `shell: true` everywhere, so git is only ever called through `execFile` with an argument array.

## 3. Data flow

1. **Detect.** `host` asks `git` for conflicted workbooks from the built-in `vscode.git` API (`mergeChanges`).
   The command **Resolve Excel Conflict** appears in Source Control, Explorer and the Command Palette.
2. **Read stages.** `git` runs `git cat-file --filters :1:<path>` (base), `:2:` (current), `:3:` (incoming) as
   binary. `--filters` lets Git LFS smudge pointer files. A missing stage means add/add (no base) or
   modify/delete. The operation in progress (merge, rebase, cherry-pick, stash pop) is read from `.git`
   state files so panes are labelled with real branch or commit names. In a rebase, stage 2 is the branch being
   rebased onto.
3. **Parse and diff in a worker.** A `worker_threads` worker runs `ooxml` (unzip with a size limit, XML parsing with
   entity expansion disabled) and `engine`. The UI thread never parses. Target: 50,000 rows per sheet.
4. **Session.** `host` keeps the merge session: hunks, resolutions, undo/redo stack, draft persistence. The
   `CustomEditorProvider` gives the dirty marker, close prompts and hot-exit recovery. Ctrl+S saves a draft in
   extension storage. Only **Accept Merge** writes the workbook.
5. **Render.** The webview receives a typed snapshot and renders a virtualised grid.
6. **Save.** `ooxml` patches the current workbook's zip (see section 6). After validation `git` runs
   `git add -- <path>`.

## 4. Merge model (engine)

Implemented in phase 2 (`src/engine`, pure TypeScript, entry point `diffWorkbook` → `createSession`).

- **Input** is a `WorkbookModel` per version: sheets with ID, name and dense rows of cells (typed value, A1 formula
  with shared formulas expanded, an opaque style fingerprint). A missing version means add/add (no base) or
  modify/delete (no side).
- **Sheets** are matched by sheet ID and name, then by name, then by ID (so an add/add whose sheets happen to
  share an ID still pairs by name). Sheets added, deleted or renamed by a side are **sheet conflicts**. A sheet
  present on only one side has no row conflicts; the sheet conflict decides whether it stays.
- **Columns:** versions with the same width are matched by position, so an edited header is an ordinary row
  change. When widths differ, columns are matched by header text (trimmed, case-insensitive), using a longest
  common subsequence so blank or repeated headers keep their order.
  - Rows are compared on the columns present on both sides.
  - A column present on only one side, or deleted by both, is a **column conflict** with the same four actions.
    Accepting the side that has the column, or either Combination, keeps it. Its cell values come from that
    side's version of each row, falling back to the base.
  - A column that a side removed at one position and added at another under the same header is reported as
    `column-moved` and blocks Accept Merge.
  - Formulas are compared with their column references mapped into the unified columns, so an inserted column
    does not change formulas that refer across it.
- **Rows** are aligned by a key column when `keyColumns` names one (header text per sheet). Otherwise they are
  aligned by row hashes with a histogram diff that falls back to Myers within an edit budget. Duplicate rows
  stay separate entries.
  - Identical aligned rows are anchors, and everything between two anchors is a change region.
  - Inside a region, a modified row is linked to its base row: by key, or (without a key) when at least half
    of the non-empty cells are equal.
  - A missing key column is a `key-column-missing` blocker.
- **Cells** compare type and value. Formula cells compare only the formula, in relative R1C1 form; the cached
  result is ignored because Excel recalculates on load. Style-only changes count only with `compareStyles`.
- **Hunks:** each side's change regions, in base coordinates, are merged when they overlap or touch. Every
  merged group is one independently resolved hunk.
  - Classification: `incoming-only` or `current-only` (the other side did not touch the range), `both-added`
    (empty base range), `delete-vs-modify` (a base row deleted by one side and modified by the other), otherwise
    `both-modified`.
  - A hunk where both sides made the same change is still a hunk, flagged `identical`.
  - Each hunk also carries per-side ranges and rows (status, base row, changed columns, `sameOnBoth`) and the
    number of rows Combination would duplicate.
  - `segments` interleave unchanged runs with hunks, giving per-side row numbers for folding and filler rows.
- **Modify/delete** is one file-level conflict. The deleting side's action deletes the file; any other action
  keeps the other side's workbook unchanged.
- **Auto-merge:** with `autoMergeOneSided`, a conflict starts as `auto-merged` only when it is one-sided and a
  base exists that proves it. Column conflicts also require that the side keeping a deleted column did not edit
  it. Auto-merged conflicts stay listed and can be changed, reverted and reset.
- **Resolutions:** Accept Incoming, Accept Current, Accept Combination (Incoming First), Accept Combination
  (Current First).
  - A side that did not touch a hunk contributes its base rows.
  - Rows identical on both sides inside a hunk appear once under Combination.
  - For a renamed sheet, Combination takes the name of the side that comes first.
- **Session:** `resolve`, `applyToScope` (sheet or workbook, unresolved conflicts only), `revert`, `reset`,
  `undo` and `redo` return new sessions over an immutable log of state snapshots. Operations that change nothing
  add no entry. `adjacentConflict` gives Previous/Next across sheets (wrapping, optionally unresolved only).
  `previewResolution` gives rows kept and discarded, duplicated rows, duplicate keys, and columns and sheets
  kept or discarded, for confirmations. `acceptMergeCheck` requires no unresolved conflicts and no blockers,
  including duplicate sheet names in the result.
- **Result:** `buildResult` describes the merged workbook as references into the three versions (a row's
  source version and its links to the other versions, plus the result columns). Unresolved hunks become
  placeholders, or current rows for the Open in Excel preview. Result cells are the source cells verbatim; the
  writer re-targets formula references to the result layout and recalculates on load.

## 5. Merge window (webview)

Layout from the mockup (`1280×820`, with VS Code Light, Dark and High Contrast frames). The chrome is two compact bars:

- **Title bar:** "<file> — Resolve Excel Conflict", muted "Merging <incoming ref> into <current ref>", then the
  unresolved count, `↑ Previous`, `↓ Next`, `Undo`, `Redo` and `Accept Merge`. Accept Merge is disabled while any
  hunk is unresolved and is primary once none are left. A `⋯` menu holds `Open in Excel…`, `Refresh` and Theme
  (Auto / Light / Dark).
- **Sheet bar:** tabs "Name (n)" or "Name ✓", the `Show only changed rows` checkbox, and the `Apply to sheet ▾` and
  `Apply to workbook ▾` menus with the four actions.
- **Two panes:** Incoming on the left, Current on the right.
  - Each header has the ref name and row count, plus buttons for the selected conflict ("Conflict 2/4 · Accept
    Incoming · Both: Incoming First" and the current equivalents).
  - Grids have Excel column letters, per-side row numbers and frozen headers.
  - Each pane has its own columns and horizontal scroll. Vertical scroll is synchronised.
  - Unchanged runs fold into "··· N rows unchanged". Filler rows keep hunks aligned.
  - An amber **conflict bar** sits above each hunk ("Conflict k/m · Accept Incoming | Accept Combination
    (Incoming First)", and the current equivalents). It shows the choice and `Revert` once resolved.
  - Column conflicts (decided in phase 2; the mockup has no frame for them) get the same bar on the column
    header. Sheet conflicts (added, deleted, renamed) get it above the grid.
- **Result pane (full width):** "Result Preview · sheet <name>" and "n conflicts remaining". Each unresolved hunk is
  a striped amber placeholder. Resolved rows carry their source tint and a Base / Incoming / Current badge.
- **Footer:** the legend (Current green, Incoming blue, Same on both lavender, Conflict amber) and key hints.
- **Open in Excel** opens a read-only temporary copy (Incoming, Current or Result preview) from extension storage,
  never the working file.
- **Refresh** re-reads git and confirms before discarding resolutions.
- **Keyboard:** F7 / Shift+F7 move between conflicts, and Ctrl+Z / Ctrl+Y undo and redo.
- **Splitters and theme:** the splitter between the panes and the result is resizable.
  - `excelMerge.theme` = `auto` (default, follows VS Code live through `--vscode-*` variables and body theme classes)
    | `light` | `dark`.
  - VS Code high contrast always wins.
  - Everything can be reached and operated by keyboard.

## 6. Saving (ooxml writer)

The workbook is never regenerated from the grid model, because that drops charts, pivot tables, macros and
styles. Instead:

1. Start from the **current** file. Patch only the worksheet parts and shared parts that the resolution
   changes. Every other zip entry is copied byte for byte.
2. Keep these consistent: cell references, shared formulas (expanded where a hunk splits them), shared strings,
   styles imported from incoming (remapped into the current `styles.xml`), merged cells, conditional formatting,
   data validation, tables, defined names, autofilters.
3. Remove `xl/calcChain.xml` with its relationship and content type, and set `fullCalcOnLoad="1"`.
4. Block, naming sheet and cell, on constructs that cannot be merged safely: pivot cache source ranges crossing
   a hunk, array formulas or data tables across a hunk, external links, and conflicting `vbaProject.bin`.
5. Pipeline: check the Excel lock file `~$name.xlsx` → back up to extension storage → write a temporary file
   next to the target → reopen and validate it → atomic rename over the original → `git add`. Any failure
   leaves the workbook, index and session unchanged.

## 7. Security and data protection

- Webview: strict Content Security Policy with a nonce, no remote resources, `localResourceRoots` limited to
  the bundled assets.
- Zip: limits on total uncompressed size, entry count and compression ratio, enforced while inflating.
- XML: DOCTYPE and entity declarations are rejected; no external entity resolution.
- No formulas or macros are evaluated. `vbaProject.bin` is copied as opaque bytes.
- No telemetry, no network calls. Logs go to a `LogOutputChannel` and never contain cell values, formulas or
  credentials (`describeErrorForLog` withholds messages of unknown errors).
- Backups and drafts live in extension storage, outside the repository, with restore and purge commands.

## 8. Errors

`ExcelMergeError` (in `shared`) carries a stable code (`EMRxxxx`), whether files changed, a next step and
whether Retry makes sense. Every command, message handler and provider method runs inside the single boundary
from `host/errorBoundary.ts`: it logs without data, shows one notification per distinct message (no stacking),
offers **Show Log** and **Retry**, and never lets a rejection escape.

## 9. Testing

| Level | Tool | Scope |
| --- | --- | --- |
| Unit | Vitest | engine, ooxml, git command building, host logic through injected adapters |
| Integration | `@vscode/test-electron` + mocha | activation, commands, custom editor, end-to-end resolution against the sample repository |
| Fidelity | Vitest + optional local Excel check | round-trip of charts, pivot tables, macros and styles |

Fixtures are generated by `npm run fixtures` from `test/fixtures/generator`, an OOXML writer that is
deliberately independent of `src/ooxml` so tests never validate the writer with itself. It produces every spec
scenario (base/current/incoming), a macro-enabled workbook with chart, pivot table, table, conditional
formatting, data validation, merged cells, defined names, autofilter, shared formula and calcChain, a
50,000-row performance set, and invalid inputs (corrupt zip, encrypted, `.xls`, `.xlsb`, zip bomb, billion
laughs, external entity). `npm run sample-repo` builds real conflicted repositories with merge, rebase,
cherry-pick or stash pop. `scripts/verify-fixtures-excel.ps1` optionally opens every fixture in a local Excel
with macros force-disabled.

Coverage gate: at least 90% branch coverage for `src/engine` and `src/ooxml` (configured in `vitest.config.mts`).

## 10. Toolchain decisions

| Decision | Reason |
| --- | --- |
| TypeScript 6.0.3, not 7.x | `typescript-eslint` 8.76 supports TypeScript `<6.1`; type-aware linting is required. |
| esbuild bundles extension, scripts and tests | One fast bundler; production build is minified and has no source maps. |
| VS Code `^1.150.0`, `@types/vscode` 1.150.0 | Chosen minimum; integration tests run on exactly this version. |
| `fflate` (MIT) for zip | Small, no dependencies, sync and streaming APIs, exposes sizes for zip-bomb limits. Dev dependency for now; becomes a runtime dependency in phase 3. |
| `fast-xml-parser` + `fast-xml-validator` (MIT) | Test-only: independent read-back and well-formedness checks of fixtures. The phase 3 parser will be chosen separately against the security requirements. |

## 11. Risks

| Risk | Mitigation |
| --- | --- |
| Patching XML breaks rarely used parts (threaded comments, slicers, timelines, sensitivity labels) | Copy untouched parts byte for byte; block when a patched part is referenced by an unknown construct; Excel-backed fidelity checks. |
| Shared formulas and style remapping across hunks | Expand shared formulas covering changed rows; dedicated round-trip tests. |
| Formulas in rows that move, or in a result with an inserted or removed column | The engine returns source cells verbatim. The writer re-targets references (`moveFormula`, column mapping), and blocks references it cannot re-target. |
| Rendered pivot table cells differ when the source data differs (they show as row hunks in phase 2) | Phase 3 reads pivot locations and excludes or blocks those ranges; the pivot cache refreshes on load. |
| Pivot caches and table ranges referencing merged rows | Detect and block or warn, naming the sheet and cell. |
| 50,000-row sheets freezing the UI | Worker thread, virtualised grid, incremental messages. |
| Rebase labels confusing users | Read `.git/rebase-merge` state and show real branch or commit names. |
| Git LFS pointer files | Always read stages with `git cat-file --filters`; clear error when LFS is missing. |
| Remote, WSL and container hosts | `extensionKind: ["workspace"]`, all file and git access on the workspace side. |
