# SheetWeave

**Resolve Git merge conflicts in Excel workbooks (`.xlsx`, `.xlsm`) without leaving VS Code.** SheetWeave compares the
conflicting versions sheet by sheet and row by row, lets you choose what to keep, and writes a valid workbook, so a
binary conflict stops being a dead end.

![SheetWeave merge window: Incoming and Current panes with a live Result preview](images/merge-window.png)

## Why SheetWeave

Git treats `.xlsx` and `.xlsm` files as binary, so a conflict leaves no markers to edit and the usual choice is to
throw one side away. SheetWeave reads the three versions Git keeps (base, current, incoming), shows exactly what
each side changed, and builds the merged workbook from your choices.

- **Familiar merge layout.** Incoming (top left), Current (top right) and a live **Result** preview (bottom),
  like VS Code's own merge editor. Panes are labelled with the real branch or commit names.
- **Row-by-row decisions.** Rows changed on only one side merge cleanly; rows changed differently on both sides
  become a conflict you resolve with **Accept Incoming**, **Accept Current**, or **Accept Combination** (both
  versions, either first).
- **Every sheet covered.** Per-sheet tabs show how many conflicts are left. **Apply to sheet** and **Apply to
  workbook** resolve many at once, and **Revert**, **Undo** and **Redo** take any choice back.
- **Safe by design.** The existing file is backed up before it is replaced, the result is validated, and a merge
  that cannot be written safely is blocked with the reason named. Workbook data is never silently dropped.
- **Works with every Git operation.** Merge, rebase, cherry-pick, revert and stash pop, plus add/add and
  modify/delete conflicts.
- **Private.** No telemetry and no network access. Formulas are never evaluated and macros never run.

## Requirements

- VS Code 1.150 or later, with the built-in **Git** extension enabled, and Git on the machine that runs the
  workspace.
- A trusted, local workspace (virtual workspaces and untrusted workspaces are not supported).
- Git LFS installed, if your workbooks are stored with it.
- Excel is not needed. **Open in Excel…** uses the default app for `.xlsx` files, if you have one.

## Resolving a conflicted Excel file

1. Start a merge, rebase, cherry-pick or stash pop that conflicts in a workbook.
2. Start **SheetWeave** from any of these:
   - the Command Palette: **SheetWeave: Resolve Excel Conflict**;
   - the file in **Source Control → Merge Changes**: the merge icon that appears on hover, or the right-click menu;
   - the open workbook: the merge icon in the editor toolbar, or **Open With… → SheetWeave (resolve merge conflict)**
     (for example after VS Code says the file is binary);
   - the Explorer's right-click menu.

   From the palette you can pick any conflicted workbook in the open repositories.
3. In the merge window, choose for each difference: **Accept Incoming**, **Accept Current**, or **Accept
   Combination** (both versions, either first). **Apply to sheet** and **Apply to workbook** do the same for every
   unresolved difference; **Revert**, **Undo** and **Redo** take a choice back.
4. When nothing is left, **Accept Merge** writes the workbook (after backing up the existing file) and runs `git
   add`. Then finish in Git as usual: commit the merge, or `git rebase --continue`.

![Resolving the four conflicts on the Customers sheet](images/customers-conflicts.png)

The panes are labelled with the real branch or commit names. In a rebase, *current* is the branch you are rebasing
onto and *incoming* is the commit being applied. When one side deleted the workbook and the other changed it, the
window offers to keep the changed file or delete it (`git rm`).

![Every conflict resolved: the Result pane shows the merged rows and Accept Merge is ready](images/resolved.png)

### Start from Source Control

Conflicted workbooks appear under **Merge Changes** in the Source Control view. Pick one and run **SheetWeave:
Resolve Excel Conflict** from its context menu.

![Source Control lists the conflicted workbooks next to the merge window](images/source-control.png)

### Light, dark and high contrast

The merge window follows your VS Code colour theme. You can also force a light or dark look from the **⋯** menu or
the `sheetWeave.theme` setting. A high-contrast theme always wins.

![The merge window in a dark theme](images/dark-theme.png)

### In the merge window

| Control | What it does |
| --- | --- |
| ↑ Previous, ↓ Next (F7, Shift+F7) | Move between conflicts, across sheets |
| Undo, Redo (Ctrl+Z, Ctrl+Y) | Take back or redo a choice |
| ⋯ → Open in Excel… | Opens a read-only copy of the incoming, current or result version. It never opens the working file |
| ⋯ → Refresh | Reads the versions from git again (asks first if you would lose choices) |
| ⋯ → Theme | Auto (follows VS Code), Light or Dark. A high-contrast theme always wins |
| Show only changed rows | Folds runs of unchanged rows |

Ctrl+S saves your choices as a draft, so you can close the window and continue later. Only **Accept Merge** changes
the workbook.

## Commands

All commands appear in the Command Palette under the **SheetWeave** category.

| Command | Purpose |
| --- | --- |
| Resolve Excel Conflict | Open the merge window for a conflicted workbook |
| Restore Backup of a Merged Workbook… | Put a workbook back as it was before a merge replaced it (asks first, refuses while Excel has it open) |
| Delete All Backups… | Remove every backup (asks first) |
| Delete All Saved Drafts… | Remove every saved draft (asks first) |
| Show Log | Open the extension's log |

## Settings

| Setting | Default | Meaning |
| --- | --- | --- |
| `sheetWeave.autoMergeOneSided` | `false` | Pre-resolve a difference as *Auto-merged* when only one side changed it and the base proves the other did not. Auto-merged differences stay listed and can be changed. Applies when a window is opened or refreshed |
| `sheetWeave.confirmHunkActions` | `true` | Ask before resolving a single difference. Apply to sheet/workbook, Reset, Refresh and Accept Merge always ask |
| `sheetWeave.theme` | `auto` | `auto`, `light` or `dark` |

## Privacy and data

- Workbooks are treated as confidential. There is no telemetry and no network access.
- The log never contains cell values or formulas.
- Backups, drafts and Open in Excel copies are kept in the extension's storage folder, outside your repository.
  Open in Excel copies are deleted when the merge window closes. Backups and drafts stay until you delete them with
  the commands above.

Problems and error codes: see [TROUBLESHOOTING.md](TROUBLESHOOTING.md). Third-party licences: [THIRD-PARTY-LICENSES.md](THIRD-PARTY-LICENSES.md).

## Known limitations

- Only `.xlsx` and `.xlsm` files. Encrypted (password-protected), `.xls` and `.xlsb` files are refused with a
  message.
- Accept Merge is blocked, with the reason named, when the merge cannot be written safely: for example incoming
  changed charts, VBA, defined names, column widths or other parts outside the cell data, a formula would refer to a
  removed cell, or a kept row carries a note. Resolve those workbooks in Excel.
- Style-only changes are not treated as conflicts.
- Unfolding all rows of a very large sheet (tens of thousands of rows) is slow; keep "Show only changed rows" on.
- **Open in Excel** does not work in Remote SSH, WSL and dev containers (the copy is made where the extension
  runs, not where Excel is).
- Resolutions you make are not undoable after the window closes, but a saved draft restores them.

## Support and feedback

Found a problem or have an idea? Please [open an issue](https://github.com/iYashvsRathore/SheetWeave/issues). Never
attach a workbook that contains confidential data; the error code and the steps you took are usually enough.

## License

MIT. See the [LICENSE](LICENSE) file.

Microsoft Excel is a trademark of Microsoft Corporation. SheetWeave is an independent project and is not affiliated
with or endorsed by Microsoft.
