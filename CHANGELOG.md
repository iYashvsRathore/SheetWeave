# Changelog

## 0.1.0 (pre-release)

- Resolve Excel Conflict: finds conflicted `.xlsx` and `.xlsm` workbooks through the built-in Git extension (Source
  Control, Explorer and Command Palette) and reads base, current and incoming from the git index.
- Merge, rebase, cherry-pick, revert and stash pop conflicts, with the real branch or commit names on each side.
  Add/add and modify/delete conflicts.
- Merge window: per-difference actions (Accept Incoming, Accept Current, Accept Combination either way), Apply to
  sheet and workbook, Revert, Undo and Redo, Previous and Next, a live result preview, Open in Excel, Refresh and a
  theme override.
- Accept Merge backs the workbook up, writes and validates the merged file, and stages it with `git add`
  (`git rm` when a deletion is chosen).
- Drafts (Ctrl+S) and hot-exit recovery of unsaved choices.
- Commands to restore a backup and to delete backups or drafts.
- Settings: `sheetWeave.autoMergeOneSided`, `sheetWeave.confirmHunkActions`, `sheetWeave.theme`.
- Entry points: Command Palette, a merge icon and right-click entry on conflicted files in Source Control, a merge icon
  in the editor toolbar, the Explorer menu, and **Open With… → SheetWeave (resolve merge conflict)** for `.xlsx` and
  `.xlsm`.
- Fixed: when one side edited the last row and the other side appended rows below it, the two changes were one
  conflict, and Accept Combination kept both the edited row and an unchanged copy of it. They are now two
  conflicts: the edit, and the appended rows.
