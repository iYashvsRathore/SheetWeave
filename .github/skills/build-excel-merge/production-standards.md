# Production release standards

This extension ships to a client. These requirements apply from phase 1 and override convenience.

## 1. User confirmation and feedback

Use `showWarningMessage` with `{ modal: true, detail }`. Name the action button after the action ("Accept Incoming", never "OK"). The detail states the file, sheet, row counts and what will be discarded. Cancel changes nothing.

| Action | Confirmation | Afterwards |
| --- | --- | --- |
| Accept on one hunk | Yes, with "Don't ask again this session" | Status message, Undo |
| Apply to sheet or Apply to workbook | Always | Summary of rows kept and discarded, Undo |
| Accept Combination on modified rows | Always: duplicated row count | Status message, Undo |
| Reset sheet or all | Always | Summary |
| Refresh with resolutions present | Always: number of resolutions discarded | Status message |
| Accept Merge | Always, with a per-sheet summary | Success notice with backup location |
| Close with unsaved resolutions | Always (save draft, discard, cancel) | |
| Restore backup, overwrite, delete draft | Always | Result notice |
| Open in Excel | Version picker only (Incoming, Current, Result preview) | Notice with the temporary copy's location |

- Navigation, scrolling, filtering, Revert and theme changes never prompt. Revert is undoable.
- Setting `excelMerge.confirmHunkActions` (default `true`) controls single-hunk prompts only.
- Every action gives visible feedback. Do not stack repeated toasts.

## 2. Graceful failure

- No unhandled rejections or silent catches. Wrap every command, message handler and provider method in one error boundary.
- Use typed errors with stable codes. Each message says what happened, whether the file was changed, and what to do next. Offer **Retry** and **Show Log** where useful.
- A failed operation leaves the workbook, git index and session as they were.
- Handle and test: git missing; built-in git disabled; not a repository; LFS not installed or object missing; corrupt zip; password-protected workbook; `.xls` or `.xlsb`; file open in Excel; read-only file or no permission; disk full; file too large; merge aborted or index changed during the session; file changed on disk; worker or webview crash.
- Long operations use `withProgress` and are cancellable. Cancel leaves no partial files.

## 3. VS Code behaviour

- Use a `CustomEditorProvider`, not a plain webview panel, so unsaved resolutions get the dirty marker, close prompts and hot-exit recovery.
- Save (Ctrl+S) stores a draft of the resolutions. Only **Accept Merge** writes the workbook and stages it.
- Declare untrusted and virtual workspaces unsupported unless tested, with a clear reason. Set `extensionKind` to `workspace`.
- Activate lazily. Dispose every listener, worker and watcher.
- Support multi-root workspaces, several repositories, several conflicted files, Remote SSH, WSL and dev containers.
- Externalise user-facing text with `vscode.l10n`. Support keyboard, screen readers and high contrast.

## 4. Data protection

- Treat workbooks as confidential client data. No telemetry and no network calls.
- Log to a `LogOutputChannel`. Never log cell values, formulas or credentials.
- Keep backups, drafts and Open in Excel temporary copies in extension storage, outside the repository. Delete the temporary copies when the session ends. Document retention, and add commands to restore and purge backups.

## 5. Quality gates

- Tests include failure injection for every case in section 2 and cancel paths for every confirmation.
- At least 90% branch coverage for `engine` and `ooxml`.
- CI runs build, lint, tests and packaging on Windows, macOS and Linux.
- `npm audit` has no unresolved high or critical findings. Produce a third-party license list.
- The `.vsix` contains no secrets, source maps with local paths, test fixtures or dev files.
- Ship README, CHANGELOG, known limitations, troubleshooting guide and `docs/RELEASE-CHECKLIST.md`.
