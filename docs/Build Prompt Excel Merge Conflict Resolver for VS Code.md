# Build Prompt: Excel Merge Conflict Resolver for VS Code

*Paste everything from “Role” onward into Claude Code, and attach the exported mockup · December 2026*

## Role

You are a principal software architect with 25+ years of experience, expert in VS Code extensions, Git internals, the Office Open XML format and TypeScript. Build a production-quality VS Code extension called **Excel Merge Resolver**. Where a requirement is ambiguous or technically risky, say so and propose an option before coding. Never silently lose workbook data.

## Problem

Git treats `.xlsx` files as binary, so a conflicted workbook has no conflict markers and cannot be merged in VS Code. Users need to see the differences sheet by sheet, row by row, choose a resolution and save a valid workbook. Any sheet, or several sheets, may conflict.

## Git integration

- Detect conflicted `.xlsx` and `.xlsm` files through the built-in `vscode.git` extension API (`mergeChanges`).
- Add **Resolve Excel Conflict** to the Source Control context menu, the Explorer context menu and the Command Palette.
- Read the three index stages as binary: `:1` base, `:2` current (ours), `:3` incoming (theirs). Use `git cat-file --filters` so Git LFS files resolve. Call git with `execFile` and an argument array, never a shell string.
- Support merge, rebase, cherry-pick and stash pop. During a rebase, “ours” is the branch being rebased onto, so label both panes with the real branch or commit names.
- Handle add/add (no base) and modify/delete conflicts explicitly.

## Diff and merge engine

Keep this a pure TypeScript module with no VS Code imports.

- Perform a three-way comparison (base, current, incoming).
- Match sheets by sheet ID, then by name. Report added, deleted and renamed sheets as sheet-level conflicts.
- Match columns by header text, so an inserted column does not mark every row as changed.
- Align rows with a user-selected key column when there is one; otherwise hash each row and run a sequence diff (histogram or Myers). Duplicate rows must survive.
- Compare values, formulas and types. Compare formulas in relative (R1C1-style) form so shifted rows are not false differences. Ignore style-only changes by default.
- Group differing rows into **hunks**. A sheet may have any number of hunks. A run of differing rows separated from
  the next by at least one unchanged row is its own hunk. Changes from both sides whose base ranges overlap or touch
  form one hunk. Classify each hunk as current only, incoming only, modified on both sides, delete versus modify, or
  added on both sides.
- Setting `excelMerge.autoMergeOneSided`, default `false`. When it is off, every hunk, one-sided ones included, waits
  for the user's choice. When it is on, a one-sided hunk is pre-resolved as auto-merged only when the base proves the
  other side did not touch it. It stays listed and can be changed or undone.

## Resolution actions

Every hunk offers exactly four actions:

| Action | Result for the hunk |
| --- | --- |
| Accept Incoming | Incoming rows only |
| Accept Current | Current rows only |
| Accept Combination (Incoming First) | Incoming rows, then current rows |
| Accept Combination (Current First) | Current rows, then incoming rows |

- A side's rows for a hunk are empty if that side added or kept nothing there, and equal to base if it did not touch
  the range. So on an incoming-only hunk, Accept Current keeps the base rows.
- A hunk action changes only that hunk. A resolved hunk can be reverted.
- **Apply to sheet ▾** applies one of the four actions to every unresolved hunk of the active sheet, and **Apply to
  workbook ▾** to the whole workbook. Both skip hunks that are already resolved or auto-merged.
- Provide undo, redo and reset.
- Accept Combination on modified rows keeps both versions, so warn first with the number of duplicated rows. With a
  key column, warn before it creates duplicate keys.

## Merge window

Use a custom editor laid out as in the mockup (`docs/Excel Merge Resolver — Merge Window Mockup.html`, light, dark
and high-contrast frames):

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
| ··· 4 rows unchanged                        | ··· 4 rows unchanged                         |
| Conflict 2/4  Accept Incoming | Accept      | Conflict 2/4  Accept Current | Accept        |
|               Combination (Incoming First)  |               Combination (Current First)    |
| 13  CUST-012  Maple Dairy  Nairobi  6,000   |     − Row deleted in Current                 |
+---------------------------------------------+----------------------------------------------+
| Result  Preview · sheet Customers                                   3 conflicts remaining |
| ⚠ Conflict 2 of 4 — unresolved. Choose an option in the Incoming or Current pane above.    |
+--------------------------------------------------------------------------------------------+
| ■ Current ■ Incoming ■ Same on both ■ Conflict        F7 / Shift+F7 · Ctrl+Z / Ctrl+Y      |
+--------------------------------------------------------------------------------------------+
```

- Incoming is on the left, current on the right, the result full width below. A draggable splitter sits between
  them.
- **Title bar**, one compact row:
  - "<file> — Resolve Excel Conflict" and "Merging <ref> into <ref>" with real names;
  - the unresolved count, **↑ Previous**, **↓ Next**, **Undo** and **Redo**;
  - **Accept Merge**, disabled until no hunk is unresolved;
  - a **⋯** menu with **Open in Excel…**, **Refresh** and **Theme**.
- **Sheet bar**, one compact row: tabs "Name (n)" or "Name ✓", **Show only changed rows** (folds unchanged runs into
  "··· N rows unchanged"), and the **Apply to sheet ▾** and **Apply to workbook ▾** menus.
- A footer line holds the legend: Current **green**, Incoming **blue**, Same on both **lavender** and Conflict
  **amber**. Changed cells get a stronger tint plus a `+` or `~` marker, so colour is not the only signal.
- Each pane header has the ref name and row count, plus buttons for the selected conflict: Accept Incoming and Both:
  Incoming First, or the current equivalents.
- Grids have Excel column letters, per-side row numbers and frozen headers. Each pane keeps its own columns and
  horizontal scroll, and vertical scroll is synchronised. Filler rows keep hunks aligned.
- An amber conflict bar sits above every hunk: "Conflict k/m · Accept Incoming | Accept Combination (Incoming First)"
  in the incoming pane, and the current equivalents in the current pane. It shows the choice and a **Revert** link
  once the hunk is resolved.
- In the result, each unresolved hunk is a striped placeholder: "Conflict k of m — unresolved". Resolved rows carry a
  Base, Incoming or Current badge.
- **Open in Excel…** (⋯ menu) asks for Incoming, Current or Result preview, and opens a read-only temporary copy
  from extension storage. It never opens the working file.
- **Refresh** (⋯ menu) re-reads git and confirms before discarding resolutions.
- **Undo / Redo** are buttons plus Ctrl+Z / Ctrl+Y. ↑ Previous / ↓ Next and F7 / Shift+F7 move between conflicts.
- **Theme:** `excelMerge.theme` = `auto` (default, follows the VS Code theme live) | `light` | `dark`, set from the
  ⋯ menu. VS Code high contrast always wins. Text contrast is at least WCAG AA, and the window supports
  keyboard-only use.

## Saving the workbook

This is the highest-risk area.

- Do not regenerate the workbook from a grid model: common libraries can drop charts, pivot tables, macros or styles.
- Start from the current file and patch only the affected XML parts inside the zip package.
- Update cell references, shared formulas, shared strings, style indexes copied from incoming, merged cells, conditional formatting, data validation, tables, defined names and filters. Remove `calcChain.xml` and set Excel to recalculate on open.
- Detect constructs you cannot merge safely (for example pivot source ranges or array formulas across a hunk) and block or warn with the sheet and cell.
- Before writing, back up the file and check for an Excel lock file (`~$name.xlsx`). Write to a temporary file, reopen it to validate, then rename it over the original.
- Run `git add` only after the user clicks **Accept Merge** and validation passes.

## Technology and quality

- TypeScript in strict mode, esbuild, React webview with a virtualised grid. Use current stable versions and pin them.
- Parse and diff in a worker thread. Target 50,000 rows per sheet without freezing the UI.
- Set a strict Content Security Policy with a nonce. Make no network calls. Limit unzipped size and disable XML entity expansion. Never execute macros or formulas.
- Keep `git`, `engine`, `ooxml` and `webview` as separate modules with typed messages between host and webview.
- Unit-test with Vitest and integration-test with `@vscode/test-electron`. Generate fixture workbooks and a conflicted repository with a script.

## Acceptance scenario

A base sheet has 100 rows. Current adds 20 rows (120 total) and incoming adds 10 different rows (110 total), all at the end, so they form one conflict hunk.

| Choice | Data rows in result | Order after row 100 |
| --- | --- | --- |
| Accept Incoming | 110 | 10 incoming |
| Accept Current | 120 | 20 current |
| Combination, incoming first | 130 | 10 incoming, 20 current |
| Combination, current first | 130 | 20 current, 10 incoming |

**Several hunks on one sheet.** Base has 100 data rows. Incoming edits data rows 10–20 and 50–70. Current edits
30–40 and 80–95. That gives four separate hunks, and each one offers all four actions.

- With `autoMergeOneSided` off, the window starts with 4 unresolved hunks. Choosing H1 Incoming, H2 Current,
  H3 Current and H4 Incoming gives 100 rows: 10–20 incoming, 30–40 current, and 50–70 and 80–95 as in base.
- With it on, the window starts with 0 unresolved hunks and 4 auto-merged ones, each still changeable.
- Resolving one hunk never changes another.
- Also test overlapping edits (10–20 against 15–25, one hunk) and inserts at different positions (two hunks).

Also test: conflicts on three sheets at once, edits to the same cell, a row deleted on one side and edited on the
other, a renamed sheet, an inserted column, Accept Combination on modified rows, and a workbook with a chart, a
pivot table and macros that must survive the save.

## Delivery plan

1. Architecture note, folder structure and risks. Wait for approval.
2. Diff and merge engine with tests.
3. Workbook writer with round-trip fidelity tests.
4. Merge window UI.
5. Git integration, packaging (`.vsix`), README and sample repository.

After each phase, run the tests, summarise what works and what does not, and stop for review.
