# Architecture: Excel Merge Resolver

Status: Phase 1 (scaffold). This note describes the target design that later phases implement.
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

- **Sheets** are matched by sheet ID, then by name. Added, deleted and renamed sheets are sheet-level conflicts.
- **Columns** are matched by header text, so an inserted column does not mark every row as changed.
- **Rows** are aligned by a user-chosen key column when one is set; otherwise rows are hashed and aligned with
  a histogram diff (falling back to Myers). Duplicate rows are kept as separate entries.
- **Cells** compare value, type and formula. Formulas are normalised to relative R1C1 form so shifted rows do
  not show false differences. Style-only changes are ignored by default.
- **Hunks:** a sheet has any number of them. A run of differing rows separated from the next by at least one
  unchanged row is its own hunk, resolved independently. Changes from both sides whose base ranges overlap or touch
  form one hunk. The kinds are `current-only`, `incoming-only`, `both-modified`, `delete-vs-modify` and
  `both-added`.
- **Auto-merge** is controlled by `excelMerge.autoMergeOneSided`, default `false`.
  - Off: every hunk waits for a choice.
  - On: a one-sided hunk is pre-resolved as auto-merged only when the base proves the other side left it untouched.
    It stays listed and can be changed or undone.
- **Resolutions:** Accept Incoming, Accept Current, Accept Combination (Incoming First) and Accept Combination
  (Current First).
  - They apply per hunk, per active sheet (Apply to sheet) or for the whole workbook (Apply to workbook). Sheet and
    workbook actions skip resolved and auto-merged hunks.
  - A side's rows for a hunk are base when that side did not touch the range, and empty when it added nothing there.
  - Revert, undo, redo and reset are operations on an immutable resolution log.
  - Accept Combination warns before duplicating modified rows, or keys when a key column is set.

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
| Pivot caches and table ranges referencing merged rows | Detect and block or warn, naming the sheet and cell. |
| 50,000-row sheets freezing the UI | Worker thread, virtualised grid, incremental messages. |
| Rebase labels confusing users | Read `.git/rebase-merge` state and show real branch or commit names. |
| Git LFS pointer files | Always read stages with `git cat-file --filters`; clear error when LFS is missing. |
| Remote, WSL and container hosts | `extensionKind: ["workspace"]`, all file and git access on the workspace side. |
