# Specification: SheetWeave

## Problem

Git treats `.xlsx` and `.xlsm` as binary, so there are no conflict markers. Show the differences per sheet and per row, let the user resolve them, and save a valid workbook. Any number of sheets may conflict.

## Git integration

- Find conflicted workbooks through the built-in `vscode.git` extension API (`mergeChanges`).
- Command **Resolve Excel Conflict** in the Source Control menu, Explorer menu and Command Palette.
- Read index stages as binary with `git cat-file --filters`: `:1:path` base, `:2:path` current, `:3:path` incoming.
- Support merge, rebase, cherry-pick and stash pop. In a rebase, "ours" is the branch being rebased onto, so show real branch or commit names.
- Handle add/add (no base) and modify/delete conflicts.

## Diff and merge engine

- Three-way comparison of base, current and incoming.
- Match sheets by sheet ID, then name. Added, deleted and renamed sheets are sheet-level conflicts.
- Match columns by header text.
- Align rows by a user-chosen key column; otherwise hash rows and run a histogram or Myers diff. Keep duplicate rows.
- Compare values, types and formulas (formulas in relative R1C1-style form). Ignore style-only changes by default.
- A sheet may contain any number of hunks. A run of differing rows separated from the next run by at least one
  unchanged row is its own hunk and is resolved independently.
- Changes from both sides whose base ranges overlap or touch form one hunk.
- Classify each hunk: incoming only, current only, both modified, delete versus modify, both added. Rows added by
  both sides at the same position form one both-added hunk.
- Setting `sheetWeave.autoMergeOneSided` (default `false`):
  - `false`: every hunk, one-sided ones included, is unresolved until the user picks an action.
  - `true`: a one-sided hunk is pre-resolved as **Auto-merged** only when the base proves the other side did not
    touch it. It stays listed, navigable and changeable with the same four actions, and can be undone.
- Clarifications approved by the user (2026-12-16, phase 2):
  - A column that exists on only one side, or that both sides deleted, is a **column conflict** with the same
    four actions.
    - Accepting the side that has the column, or either Combination, keeps it; its values come from that side.
    - Rows are compared on the columns both sides have, so an inserted column does not mark every row as changed.
  - Rows identical on both sides inside a hunk ("Same on both") appear once under Accept Combination.
  - Formula cells compare the formula only (relative R1C1). The cached result is ignored because Excel
    recalculates on load.
  - Scenario 3's "1, 2 and 1" are per-sheet counts (Orders, Customers, Summary), four hunks in total.
- Clarifications approved by the user (2026-12-17, phase 3):
  - An incoming change outside the cell data that the writer cannot merge **blocks** Accept Merge, naming what
    changed. This covers VBA, charts, notes, defined names, column widths, sheet settings and other parts.
    - Volatile state Excel rewrites on every save is ignored: selection, active cell, scroll position, selected
      tab, window size, calculation version, document properties and the thumbnail.
  - Notes on rows that move are moved with them. Accept Merge blocks when a kept row from incoming carries a
    note, when a noted row is removed, or when threaded comments would move.
  - A formula that refers to a cell the merge removes blocks, naming the sheet and cell; it is never written
    as `#REF!`.
  - Style-only edits are not conflicts (see above), so a style-only edit incoming made to a cell the result
    takes from current is not merged.

## Resolution actions

| Action | Result for the hunk |
| --- | --- |
| Accept Incoming | Incoming rows only |
| Accept Current | Current rows only |
| Accept Combination (Incoming First) | Incoming, then current |
| Accept Combination (Current First) | Current, then incoming |

- For a hunk, "incoming rows" and "current rows" are that side's rows in the hunk's range. They are empty if the
  side deleted or added nothing there, and equal to base if the side did not touch it. So on an incoming-only hunk,
  Accept Current keeps the base rows and discards the incoming change.
- A hunk action changes only that hunk. Other hunks keep their state.
- **Apply to sheet ▾** applies one of the four actions to every unresolved hunk of the active sheet, and
  **Apply to workbook ▾** to every unresolved hunk in the workbook. Auto-merged and already resolved hunks are left
  alone.
- Each resolved or auto-merged hunk can be reverted to unresolved. Undo, redo and reset sheet or all.
- Accept Combination on modified (not added) rows keeps both versions of each row. Warn first and give the number
  of duplicated rows.
- With a key column, warn before creating duplicate keys.

## Merge window

A custom editor with a React webview and virtualised grid. The layout follows the mockup
`docs/SheetWeave — Merge Window Mockup.html`. Where the mockup and this spec differ, this spec wins.

```
+--------------------------------------------------------------------------------------------+
| sales-report.xlsx — Resolve Excel Conflict  Merging feature/q4 into main                   |
|                    6 unresolved [↑ Previous] [↓ Next] [Undo] [Redo] [Accept Merge] [⋯]     |
+--------------------------------------------------------------------------------------------+
| [Orders (1)] [Customers (3)] [Summary (2)]  [x] Show only changed rows                     |
|                                              · Apply to sheet ▾ · Apply to workbook ▾      |
+---------------------------------------------+----------------------------------------------+
| Incoming  feature/q4 · 31 rows              | Current  main · 30 rows                      |
|   Conflict 2/4 [Accept Incoming] [Both: Inc.] |   Conflict 2/4 [Accept Current] [Both: Cur.] |
|    A         B          C        D          |    A         B          C        D           |
| ··· 4 rows unchanged                        | ··· 4 rows unchanged                         |
| Conflict 1/4  ✓ Resolved: Accept Incoming   | Conflict 1/4  ✓ Resolved: Accept Incoming    |
| 6  CUST-005  Zen Labs  Osaka  20,000        | 6  CUST-005  Zen Labs  Osaka  15,000         |
| Conflict 2/4  Accept Incoming | Accept      | Conflict 2/4  Accept Current | Accept        |
|               Combination (Incoming First)  |               Combination (Current First)    |
+---------------------------------------------+----------------------------------------------+
| Result  Preview · sheet Customers                                   3 conflicts remaining |
| ⚠ Conflict 2 of 4 — unresolved. Choose an option in the Incoming or Current pane above.    |
+--------------------------------------------------------------------------------------------+
| ■ Current ■ Incoming ■ Same on both ■ Conflict        F7 / Shift+F7 · Ctrl+Z / Ctrl+Y      |
+--------------------------------------------------------------------------------------------+
```

Title bar (one compact row):

- "<file> — Resolve Excel Conflict", then muted "Merging <incoming ref> into <current ref>" with real branch or
  commit names.
- On the right:
  - the workbook's unresolved count ("6 unresolved", or "✓ All resolved");
  - **↑ Previous** and **↓ Next**, which move between conflicts across sheets;
  - **Undo** and **Redo**;
  - **Accept Merge**, which is disabled while any hunk is unresolved and becomes the primary button when none are
    left;
  - a **⋯** menu with **Open in Excel…**, **Refresh** and **Theme** (Auto (VS Code), Light, Dark).

Sheet bar (one compact row):

- One tab per sheet, labelled "Name (n)" with its unresolved count, or "Name ✓" when nothing is left. The active
  tab uses the primary button colour.
- On the right: **Show only changed rows** (on by default; folds unchanged runs), then **Apply to sheet ▾** and
  **Apply to workbook ▾**. Each menu offers the four actions, with the number of hunks they will change.

Legend and colours (a slim footer line, with key hints):

- Current **green**, Incoming **blue**, Same on both **lavender** (rows inside a hunk that are identical on both
  sides, such as the same row added by both), Conflict **amber**.
- Changed cells use a stronger tint plus a `+` or `~` marker, so colour is never the only signal.

Incoming (left) and Current (right) panes:

- Header: "Incoming" in the blue accent or "Current" in the green accent, then the ref name and row count.
- On the right of the header, buttons for the selected conflict ("Conflict 2/4"): **Accept Incoming** and
  **Both: Incoming First**, or **Accept Current** and **Both: Current First**. The chosen one shows as pressed with
  a ✓.
- Excel column letters (A, B, C…), row numbers (each pane uses its own side's numbering) and a frozen header.
- Each pane keeps its own column layout and widths, with independent horizontal scrolling and synchronised vertical
  scrolling.
- Unchanged runs fold to "··· N rows unchanged", and a click expands them. Filler rows keep hunks aligned when the
  sides have different row counts.
- An amber conflict bar above each hunk:
  - Incoming pane: "Conflict k/m  Accept Incoming | Accept Combination (Incoming First)"
  - Current pane: "Conflict k/m  Accept Current | Accept Combination (Current First)"
  - After resolution, the bar shows the choice and a **Revert** link. Auto-merged hunks are labelled "Auto-merged".
- A draggable splitter between the panes and the result.

Result pane (full width, live):

- Header "Result  Preview · sheet <name>", with "n conflicts remaining" in amber, or "No conflicts" in green.
- Each unresolved hunk is a striped amber placeholder: "⚠ Conflict k of m — unresolved. Choose an option in the
  Incoming or Current pane above."
- Resolved rows show the tint and badge of their source: Base, Incoming or Current.

Buttons and keys:

- **Open in Excel…** (⋯ menu):
  1. Ask which version to open: Incoming, Current or Result preview.
  2. Write a read-only temporary copy to extension storage, outside the repository, and open it with the system's
     default app. In a Result preview, unresolved hunks keep the current rows, and the picker states how many there
     are.
  3. Delete the copies when the session ends.
  - It never opens the working file, so an Excel lock cannot block Accept Merge.
- **Refresh** (⋯ menu): re-read the git stages and the file on disk. Confirm first if it would discard resolutions.
- **Undo / Redo:** the buttons, plus Ctrl+Z / Ctrl+Y (Cmd on macOS). F7 / Shift+F7 go to the next / previous
  conflict across sheets. After a resolution, focus moves to the next unresolved hunk. Everything is reachable
  with Tab.

Theme:

- Setting `sheetWeave.theme`: `auto` | `light` | `dark`, default `auto`. The ⋯ menu's Theme items write this setting.
- `auto` follows the active VS Code theme through the `--vscode-*` CSS variables and the `vscode-light`,
  `vscode-dark` and `vscode-high-contrast` body classes, and updates live when the theme changes.
- A VS Code high-contrast theme always wins over the override.
- Diff colours are defined for light, dark and high contrast, with text contrast of at least 4.5:1 (WCAG AA).

## Saving

- Do not rebuild the workbook from a grid model. Start from the current file and patch only the affected XML parts in the zip.
- Keep consistent: cell references, shared formulas, shared strings, styles imported from incoming, merged cells, conditional formatting, data validation, tables, defined names, filters.
- Remove `calcChain.xml` with its references and set full recalculation on load.
- Block or warn, naming sheet and cell, on constructs that cannot be merged safely.
- Check for the lock file `~$name.xlsx`, back up, write a temporary file, reopen to validate, then rename over the original.
- Run `git add` only after **Accept Merge** and successful validation.

## Technology

- TypeScript strict, esbuild, Vitest, `@vscode/test-electron`. Current stable versions, pinned.
- npm scripts: `build`, `lint`, `test`, `test:integration`, `package`.
- Folders: `src/git`, `src/engine`, `src/ooxml`, `src/host`, `src/webview`. Typed host-webview messages.
- Parse and diff in a worker thread; 50,000 rows per sheet without freezing the UI.
- Strict webview CSP with nonce, no network calls, unzip size limit, no XML entity expansion, never execute macros or formulas.

## Acceptance scenarios

### Scenario 1: both sides append

Base has 100 data rows. Current appends 20 rows (120). Incoming appends 10 different rows (110). This is one hunk.

| Choice | Result rows | Order after row 100 |
| --- | --- | --- |
| Accept Incoming | 110 | 10 incoming |
| Accept Current | 120 | 20 current |
| Combination, incoming first | 130 | 10 incoming, 20 current |
| Combination, current first | 130 | 20 current, 10 incoming |

### Scenario 2: several hunks on one sheet

Base has 100 data rows. Incoming edits data rows 10–20 and 50–70. Current edits data rows 30–40 and 80–95. The
engine produces 4 hunks: H1 10–20 incoming only, H2 30–40 current only, H3 50–70 incoming only, H4 80–95 current only.

| `autoMergeOneSided` | Choices | Unresolved before | Result |
| --- | --- | --- | --- |
| `false` | H1 Incoming, H2 Current, H3 Current, H4 Incoming | 4 | 100 rows: 10–20 incoming, 30–40 current, 50–70 base, 80–95 base |
| `false` | H1 Combination (Incoming First), H2–H4 Accept Incoming | 4 | 111 rows; duplicate warning for H1 |
| `true` | none | 0, with 4 auto-merged listed | 10–20 incoming, 30–40 current, 50–70 incoming, 80–95 current |
| `true` | change H3 to Accept Current | 0 | as above, but 50–70 base; H1, H2 and H4 unchanged |

Accept Merge stays disabled while any hunk is unresolved. Resolving one hunk never changes another.

Variants:

- Incoming edits 10–20 and current edits 15–25. This gives one both-modified hunk over base 10–25.
- Incoming inserts 5 rows after row 20 and current inserts 3 rows after row 60. This gives two hunks with correct
  per-side row numbers and filler rows.

### Scenario 3: the `sales-report.xlsx` fixture

With default settings, it has 7 hunks:

- Orders 1: both append.
- Customers 4:
  - CUST-005 credit limit edited on both sides;
  - CUST-012 deleted by current and edited by incoming;
  - CUST-020 name edited by incoming only;
  - CUST-025 credit limit edited by current only.
- Summary 2: both change the count and total formulas; incoming changes the report owner.

With `autoMergeOneSided` set to `true`, three hunks remain: 1, 2 and 1.

Edge cases to test: three conflicting sheets, several separate hunks on one sheet, overlapping edits from both sides,
Accept Combination on modified rows, same cell edited on both sides, delete versus edit, renamed sheet, inserted
column, duplicate rows, add/add, and a workbook with a chart, pivot table and macros.
