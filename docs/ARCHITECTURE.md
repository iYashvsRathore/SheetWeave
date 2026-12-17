# Architecture: SheetWeave

Status: Phases 1 (scaffold), 2 (engine), 3 (workbook reader and writer), 4 (merge window) and 5 (git integration) are
built. Phase 6 is release hardening.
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
  merged group is one independently resolved hunk. Exception: a pure insertion by one side that only touches the
  edge of an edit or deletion by the other side (for example current edits the last row while incoming appends
  rows below it) is its own hunk. Otherwise Accept Combination would list the other side's unchanged copy of the
  edited row twice. Same-side neighbours, insertions by both sides at one place, and a change that itself inserts
  rows at that edge still share a hunk (`separateFromNeighbour` in `diff.ts`).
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
  - `sheetWeave.theme` = `auto` (default, follows VS Code live through `--vscode-*` variables and body theme classes)
    | `light` | `dark`.
  - VS Code high contrast always wins.
  - Everything can be reached and operated by keyboard.

## 5a. Merge window as built (phase 4)

The window follows the layout above. Where the build chose something the spec leaves open, it is listed here and
in `docs/PROGRESS.md`.

**Opening a window.** Phase 5 builds sessions from git stages. Until then a **merge session file**
(`*.sheetweave.json`, parsed by `host/sessionFile.ts`) names the base, current and incoming workbooks on disk, the
pane labels and where Accept Merge writes (`output`). The development command **Open Fixture Session
(Development)** writes one for a generated scenario into extension storage and opens it. The custom editor
(`sheetWeave.mergeWindow`) is the default editor for these files.

**Threads and messages.**

```
webview (React) ⇄ MergeEditorProvider ⇄ MergeController ⇄ ServiceApi ⇄ worker thread: ServiceHost → MergeService
                  (vscode glue)        (confirmations)    (RPC proxy)                  (ooxml + engine)
```

- `MergeService` (`host/mergeService.ts`) owns the three source workbooks, the engine session, the view state
  (active sheet, selected conflict, folds) and the Accept Merge pipeline. It has no VS Code import. The worker
  (`dist/worker.js`) runs it, so reading, diffing and writing never run on the extension host's thread.
- `ServiceHost` (`host/rpc.ts`) answers a fixed list of methods. A typed `ExcelMergeError` crosses the boundary
  with its code, "files changed" flag and next step; the message of any other error is withheld.
  `createWorkerService` (`host/workerClient.ts`) rejects pending calls and reports once when the worker crashes or
  exits; the next load starts a new worker.
- `MergeController` (`host/controller.ts`) is the only place that decides when to ask the user. It has no VS Code
  import: dialogs, progress, files and settings come in through `ControllerDeps`, so every confirmation and cancel
  path is unit tested.
- `viewModel.ts` turns a session into a JSON `Snapshot` (`shared/messages.ts`) for the active sheet: aligned grid
  lines for both panes, the result lines, tabs, counts, and apply counts. Messages from the webview are validated
  by `parseWebviewMessage`.

**Confirmations** (production standards, section 1), all `showWarningMessage` with `{ modal: true, detail }` and a
button named after the action:

| Action | Behaviour |
| --- | --- |
| Accept on one hunk | Asks while `sheetWeave.confirmHunkActions` is on, with "…and don't ask again this session" |
| Combination that duplicates modified rows, or creates duplicate keys | Always asks, with the counts, whatever the setting |
| Apply to sheet / workbook | Always asks: scope, conflicts changed, rows kept and discarded; summary afterwards |
| Reset sheet / all | Always asks: number of resolutions returned to unresolved |
| Refresh | Asks only when resolutions would be discarded |
| Accept Merge | Writes in memory first (blockers are reported before any prompt), then asks with a per-sheet summary, then saves with progress and Cancel |
| Open in Excel | Quick pick: Incoming, Current, Result preview (with the number of unresolved conflicts that keep current) |
| Revert, navigation, folds, filter, theme | Never ask |

Every resolution shows a notice in the window (polite live region, with Undo) and a status bar message.

**Saving and drafts.** The editor is a `CustomEditorProvider`. A resolution marks the document dirty; Ctrl+S saves
a draft (conflict ids and chosen actions only) under extension storage, hot exit backs the same draft up, and the
close prompt is VS Code's own. A draft made for other workbook versions is ignored with a message. Only Accept
Merge writes the workbook (`MergeService.prepareAccept` → `commitAccept` → `saveWorkbook`).

**Open in Excel** writes a read-only copy to `globalStorage/open-in-excel/session-*`, opens it with the system's
default app, and deletes the folder when the window closes. Folders older than a day are removed at activation.

**Webview.** `src/webview` (React 19, bundled to `dist/webview/main.js` and `main.css`):

- `VirtualGrid` renders only the lines in view (fixed 24 px lines). Panes share the vertical position and keep
  their own horizontal scroll. Folded runs, conflict bars and placeholders are one line each, so a sheet with
  50,000 unchanged rows costs one line unless the user unfolds it.
- Column conflicts, sheet conflicts and the file conflict appear in a strip above the panes with the four actions.
- Theme: the root carries `data-theme` = `auto` | `light` | `dark` | `hc`. `hc` is set whenever the body has a
  VS Code high-contrast class and wins over the setting. `auto` reads the `--vscode-*` variables and picks the
  diff colours from the body class; a `MutationObserver` follows theme changes live. A test checks every diff
  colour pair against 4.5:1.
- CSP: `default-src 'none'`, scripts by nonce, styles from the extension's own folder. Column widths are set
  through the CSSOM, which the CSP allows.
- Strings: `shared/strings.ts` is the only catalog. The host passes each through `vscode.l10n.t` and sends the
  translated map to the webview. `l10n/bundle.l10n.json` is generated (`npm run l10n`) and a test keeps it in step.

**Known shape limits** are in `docs/PROGRESS.md`.

## 5b. Git integration as built (phase 5)

**`src/git`** (Node only, no `vscode` import; lint enforces it). Every call is `execFile` with an argument array
(`runner.ts`); output is read as bytes, and a non-zero exit is returned, not thrown, so callers decide. Only a git
that cannot start throws (`EMR0600` missing, `EMR0605` other). Typed errors never copy git's stderr, which can hold
paths.

| Step | Git command | Notes |
| --- | --- | --- |
| Repository and relative path | `rev-parse --show-toplevel --show-prefix` | Run next to the file; "not a git repository" → `EMR0602` |
| Which stages exist | `ls-files -u -z -- :(literal)<path>` | `:(literal)` keeps `[`, `*` and spaces in names from acting as patterns. No entry → `EMR0603` |
| Read a version | `cat-file --filters :<n>:<path>` | `--filters` applies Git LFS. A pointer file, or stderr that mentions LFS → `EMR0604` |
| Names of the sides | `symbolic-ref`, `for-each-ref --points-at`, `show -s --format=%h %s`, files in the git directory | See below |
| Still the same conflict? | `ls-files -u` again, compared stage by stage | Different or gone → `EMR0606`, nothing written |
| Resolved | `add -- :(literal)<path>` | After a validated write |
| Resolved by deletion | `rm -f -- :(literal)<path>` | modify/delete, deleting side chosen |

Names of the sides (`detectOperation`), `current` = stage 2, `incoming` = stage 3:

| Operation | Detected by | current | incoming |
| --- | --- | --- | --- |
| merge | `MERGE_HEAD` | `HEAD`'s branch | the name in `MERGE_MSG` ("Merge branch 'x'"), else a ref pointing at `MERGE_HEAD`, else the short commit |
| rebase | `rebase-merge/onto` or `rebase-apply/onto` | the branch (or short commit) at `onto`: the branch being rebased onto | `REBASE_HEAD`: short hash and subject |
| cherry-pick | `CHERRY_PICK_HEAD` | `HEAD`'s branch | short hash and subject |
| revert | `REVERT_HEAD` | `HEAD`'s branch | "revert of" short hash and subject |
| stash pop or apply | none of the above | `HEAD`'s branch | "stash" |

A detached `HEAD` is named by a branch pointing at it, else by its short commit.

**Host.** `sessionSource.ts` defines `SessionSource` (name, output path, `read`, optional `verify` and `finish`).
Two exist: `descriptorSource` (the development session file, phase 4) and `GitSource`. The editor, controller and
service do not know which one they have.

- `Resolve Excel Conflict` (`resolveCommand.ts`) takes a URI (Explorer), a Source Control resource, or nothing. With
  nothing it asks the built-in Git extension for the open repositories' merge changes (`gitApi.ts`) and offers a
  quick pick. It checks the extension (`.xls`, `.xlsb` and other files are refused), reads the conflict from git
  with progress, then opens the custom editor on the working file with `vscode.openWith`. Errors are raised before
  any window opens.
- `gitApi.ts` declares the slice of the Git extension API it uses (`getAPI(1)`, `repositories`,
  `state.mergeChanges`, `git.path`, `openRepository`). It is not part of `@types/vscode`; the shape was checked
  against `extensions/git/src/api/git.d.ts` and the integration tests run it against the real extension. A disabled
  or missing extension gives `EMR0601`. The git executable is the one VS Code uses (`git.path`).
- Accept Merge, in order: build the result in memory (blockers first), confirm, `beforeAccept` (`verifyUnchanged`),
  save (lock check, changed-on-disk check, backup, temporary file, validation, rename), `afterAccept` (`git add`, or
  `git rm` after backing the file up), record the backup. A modify/delete conflict keeps one side's file as it is
  (written through the same save pipeline) or deletes it.
- The working file's hash is taken when the window reads the conflict; if the file changed on disk, nothing is
  written (`EMR0403`).
- `backups.ts` and `maintenance.ts`: each backup has a sidecar `<backup>.json` naming the file it came from.
  **Restore Backup** lists them, asks, refuses while `~$name` exists, and copies through a temporary file. **Delete
  All Backups** and **Delete All Saved Drafts** show the number of files and bytes and ask first.

**What git does next is the user's.** After the last file is staged, `git commit` (merge, cherry-pick) or
`git rebase --continue` finishes the operation; tests run both.

## 6. Reading and saving (ooxml)

Implemented in phase 3 (`src/ooxml`). Entry points: `readWorkbook`, `writeMergedWorkbook`, `validateWorkbook`
and `saveWorkbook`.

**Reading** (`detect`, `zip`, `xml`, `package`, `styles`, `sharedStrings`, `reader`):

- The file kind is detected first:
  - a compound file with `EncryptionInfo` is encrypted (`EMR0202`); any other compound file is `.xls` (`EMR0203`);
  - a zip whose main part is binary is `.xlsb` (`EMR0204`);
  - anything else that is not a zip is `EMR0200`.
- Zip:
  - entries are read from the central directory and inflated on demand;
  - entry count, entry size, total size and compression ratio are enforced while inflating, so a zip bomb stops
    at the limit;
  - CRC and sizes are verified;
  - ZIP64, encryption, other compression methods, duplicate and `..` names are rejected.
- XML: a strict tokenizer written for this project rejects DOCTYPE and every entity except the five predefined
  ones and character references (`EMR0206`), and checks well-formedness (`EMR0207`).
- The model: each cell is both the engine's `Cell` and the writer's source record (style index, type, raw
  value, formula attributes, inline string, unknown children).
  - Shared formulas are expanded, and array and data-table members are marked.
  - Pivot table output cells are left out of the engine model, so refreshed pivot values never become conflicts.
- 50,000 rows read in about 0.8 s.

**Writing** (`layout`, `references`, `writer`, `parts`). The workbook is never regenerated from the grid model:

1. **Start from current.** Every untouched zip entry is copied with its original compressed bytes.
2. **Map rows and columns.** For each sheet and version, `layout` maps rows and columns into the result.
   - Ranges follow Excel: they grow over rows inserted inside them and shrink when end rows are removed.
   - Positions past the used area shift.
3. **Rewrite only what changed.** A worksheet is rewritten only when its rows, columns or formulas change.
   - Cells keep their source formatting: styles from other versions are imported and reused when identical.
   - Strings are merged into the shared string table.
   - Shared formulas are written as explicit formulas.
   - Array formulas and data tables move as blocks.
4. **Re-target every reference** (`references`) through the layouts:
   - formulas in all sheets, defined names, conditional formatting and validation (`sqref` and formulas,
     including `x14` extensions);
   - merged cells, hyperlinks, filters and sort state, page breaks, protected ranges, ignored errors,
     cell watches and views;
   - tables, drawing anchors, notes (comment refs and VML anchors), chart series, pivot cache sources and
     pivot locations.
   - A reference to removed cells or sheets is a blocker, never `#REF!`.
5. **Copy and remove sheets.**
   - A sheet only incoming has is copied with its tables, drawings, charts, notes and local names. Table ids and
     VML shape blocks are renumbered.
   - Deleted sheets are removed with the parts only they use.
   - Renamed sheets are renamed in every reference.
6. **Recalculate on load.** `calcChain.xml` is removed and `fullCalcOnLoad="1"` is set. Pivot caches whose
   source changed get `refreshOnLoad="1"`.
7. **Blockers.** The writer returns blockers (`WriteBlocker`, see `issues.ts`) that name the sheet, cell, part or
   name:
   - a removed reference, a removed sheet, or an external or 3D reference copied from incoming;
   - a missing name or table;
   - split array formulas or merged cells, a changed pivot output area;
   - a removed note or hyperlink, threaded comments that would move;
   - table header or column changes, a table name conflict;
   - unsupported parts and cell metadata;
   - engine blockers;
   - **incoming changes outside the cell data**.
8. **Incoming changes outside the cell data** (`changes`). These are compared in base coordinates (current when
   there is no base) and block when incoming changed them and current did not make the same change:
   - VBA, defined names, named cell styles, workbook settings and other parts;
   - sheet order and visibility;
   - sheet settings, views, column and row formats, merged cells, conditional formatting, validation,
     hyperlinks and filters;
   - tables, drawings, charts, notes, comments, pivot tables and caches.
   - Volatile state is ignored: selection, active cell, scroll position, selected tab, window size, calc
     version, document properties and the thumbnail.
9. **Two modes.** `final` refuses unresolved conflicts and blockers. `preview` (Open in Excel) keeps current for
   unresolved conflicts and returns blockers as warnings.

**Validation and saving** (`validate`, `save`):

- `validateWorkbook` reopens the output with the production reader and checks:
  - content types, relationship targets and well-formed XML;
  - no `calcChain`;
  - the sheet list;
  - every cell's value, formula and style fingerprint against what the writer intended.
- `saveWorkbook`:
  1. refuses when `~$name` exists (`EMR0400`) or the file changed since it was read (`EMR0403`);
  2. backs up to the given folder;
  3. writes a temporary file next to the target, reads it back and validates it;
  4. renames it over the original.
  - File-system errors map to `EMR0400`–`EMR0405`.
  - Any failure removes the temporary file and leaves the original untouched.
  - `git add` happens in phase 5.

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
| Unit | Vitest | engine, ooxml, host logic (session, controller, RPC, drafts, copies, backups), and `src/git` against real git repositories built by `npm run sample-repo`'s generator for merge, rebase, cherry-pick, revert and stash pop |
| End to end | Vitest | real conflicts resolved through the controller: stages read, workbook written, `git add`, then `git commit` or `git rebase --continue` succeeds |
| Component | Vitest + jsdom + Testing Library | the React merge window: every button, menu and key, theme, ARIA, virtualisation, contrast of the colour tokens |
| Integration | `@vscode/test-electron` + mocha | activation, commands, the custom editor with the real worker thread, dirty state, draft save and restore |
| Fidelity | Vitest + optional local Excel check | round-trip of charts, pivot tables, macros and styles |

Fixtures are generated by `npm run fixtures` from `test/fixtures/generator`, an OOXML writer that is
deliberately independent of `src/ooxml` so tests never validate the writer with itself. It produces every spec
scenario (base/current/incoming), a macro-enabled workbook with chart, pivot table, table, conditional
formatting, data validation, merged cells, defined names, autofilter, shared formula and calcChain, a
50,000-row performance set, and invalid inputs (corrupt zip, encrypted, `.xls`, `.xlsb`, zip bomb, billion
laughs, external entity). `npm run sample-repo` builds real conflicted repositories with merge, rebase,
cherry-pick or stash pop. `scripts/verify-fixtures-excel.ps1` optionally opens every fixture in a local Excel
with macros force-disabled. `npm run merged` writes the merge result of every fixture for each of the four
actions through the production reader and writer, and `scripts/verify-merged-excel.ps1` opens them in Excel and
compares every cell value and formula, the VBA project, and (for `layout-shift`) the moved name, conditional
format, validation, note, hyperlink, chart series, merged cells and recalculated total.

Coverage gate: at least 90% branch coverage for `src/engine` and `src/ooxml` (configured in `vitest.config.mts`).

## 10. Toolchain decisions

| Decision | Reason |
| --- | --- |
| TypeScript 6.0.3, not 7.x | `typescript-eslint` 8.76 supports TypeScript `<6.1`; type-aware linting is required. |
| esbuild bundles extension, scripts and tests | One fast bundler; production build is minified and has no source maps. |
| VS Code `^1.150.0`, `@types/vscode` 1.150.0 | Chosen minimum; integration tests run on exactly this version. |
| `fflate` 0.8.4 (MIT) for zip | Small, no dependencies, streaming inflate lets limits apply while inflating. Runtime dependency since phase 3 (bundled into `dist/`). |
| Strict XML tokenizer written for this project | Chosen by the user in phase 3: no dependency, rejects DOCTYPE and entities by construction, keeps prefixes and attribute order, and scans 50,000-row sheets quickly. |
| `fast-xml-parser` + `fast-xml-validator` (MIT) | Test-only: independent read-back and well-formedness checks of fixtures and merged output, so the writer is never validated only by its own reader. |
| `react` and `react-dom` 19.3.1 (MIT) | The spec's React webview. Bundled into `dist/webview/main.js` only. Approved by the user in phase 4. |
| Own windowing code, no virtualisation library | Approved by the user in phase 4: lines have a fixed height, so `webview/virtual.ts` is about thirty lines. |
| `jsdom` 31.3.0, `@testing-library/react` 16.3.3 and `@testing-library/dom` 10.4.2 (all MIT), `@types/react`, `@types/react-dom` (MIT) | Dev only. Component tests of the merge window (buttons, menus, keyboard, ARIA, theme) in Vitest. Approved by the user in phase 4. |

## 11. Risks

| Risk | Mitigation |
| --- | --- |
| Patching XML breaks rarely used parts (threaded comments, slicers, timelines, sensitivity labels) | Copy untouched parts byte for byte; block when a patched part is referenced by an unknown construct; Excel-backed fidelity checks. |
| Shared formulas and style remapping across hunks | Expand shared formulas covering changed rows; dedicated round-trip tests. |
| Formulas in rows that move, or in a result with an inserted or removed column | Done in phase 3: the writer re-targets every reference through per-version layouts and blocks references to removed cells. |
| Rendered pivot table cells differ when the source data differs | Done in phase 3: pivot output is left out of the engine model, the pivot cache refreshes on load, and rows from another version over pivot output block. |
| Merging rejects a workbook because incoming changed something the writer cannot merge | By the user's choice every such change blocks, naming what changed. Comparison is in base coordinates, so changes that only follow inserted rows, and volatile view state, do not block. |
| Pivot caches and table ranges referencing merged rows | Detect and block or warn, naming the sheet and cell. |
| 50,000-row sheets freezing the UI | Worker thread, virtualised grid, incremental messages. |
| Rebase labels confusing users | Read `.git/rebase-merge` state and show real branch or commit names. |
| Git LFS pointer files | Always read stages with `git cat-file --filters`; clear error when LFS is missing. |
| Remote, WSL and container hosts | `extensionKind: ["workspace"]`, all file and git access on the workspace side. |
