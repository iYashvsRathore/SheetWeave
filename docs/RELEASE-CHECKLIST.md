# Release checklist

Status: **not ready to ship to the client until the "Not met" and "Partly met" items in section 6 are closed or
accepted in writing.** Every line below was checked on 2026-12-17 on Windows (Node 24.18, git 2.54, Git LFS 3.7,
VS Code 1.150.0). Re-run the commands in section 7 before release.

Legend: **Met** = implemented and tested or measured. **Partly** = implemented, with a named gap. **Not met** =
not done or not verifiable here.

## 1. User confirmation and feedback

| Requirement | Status | Evidence |
| --- | --- | --- |
| Modal `showWarningMessage` with `detail`; button named after the action; Cancel changes nothing | Met | `test/unit/host/controller.test.ts` (every prompt: button text, detail, cancel path); integration `gitConflict.test.ts` for Restore and purge |
| Accept on one hunk: asks, "don't ask again this session", status message and Undo | Met | controller tests: prompt, `don't ask again`, notice with Undo |
| `sheetWeave.confirmHunkActions` controls single-hunk prompts only | Met | controller test: off for a plain hunk; duplicate warning still asks; Apply/Reset/Refresh/Accept still ask |
| Apply to sheet / workbook: always asks; summary of rows kept and discarded; Undo | Met | controller tests |
| Accept Combination on modified rows: always asks with duplicated row count; duplicate-key warning | Met | controller tests (duplicate rows, duplicate keys, cancel) |
| Reset sheet or all: always asks; summary | Met | controller tests |
| Refresh with resolutions: asks with the count; no prompt when none | Met | controller tests |
| Accept Merge: always asks with per-sheet summary; success notice with backup location | Met | controller tests; `gitSession.test.ts` |
| Close with unsaved resolutions: save draft, discard, cancel | Met (VS Code's own prompt) | `CustomEditorProvider` dirty marker; integration test marks dirty, saves, restores. The prompt itself is VS Code's and was not automated |
| Restore backup, overwrite, delete draft: always asks; result notice | Met | integration `gitConflict.test.ts` (prompt text, button, result message) |
| Open in Excel: version picker only; notice with the copy's location | Met | controller tests |
| Navigation, scrolling, filtering, Revert, theme never prompt; Revert undoable | Met | controller tests assert no confirmation |
| Visible feedback for every action; no stacked toasts | Met | notice line (live region) plus one replacing status-bar message; error boundary de-duplicates identical messages (`errorBoundary.test.ts`) |

## 2. Graceful failure

| Requirement | Status | Evidence |
| --- | --- | --- |
| One error boundary around every command, message handler and provider method | Met | `host/errorBoundary.ts`; every command and the webview handler are registered through `guard`; `errorBoundary.test.ts` |
| Typed errors with stable codes, what happened, files changed or not, next step; Retry and Show Log | Met | `shared/errors.ts` (`EMR0000`–`EMR0608`); `TROUBLESHOOTING.md` documents all codes and a test fails if one is missing |
| No silent catches | Met | lint rules; the few intentional ones (cleanup after failure, best-effort worker cancel) carry a comment naming why |
| git missing | Met | `test/unit/git/git.test.ts` (`EMR0600`) |
| Built-in git disabled | Met | integration `gitConflict.test.ts` (three ways: missing, disabled, API throws) |
| Not a repository | Met | `git.test.ts`, integration |
| LFS not installed or object missing | Partly | `git.test.ts` simulates both (stderr and pointer file). Never run against a real LFS server |
| Corrupt zip, password-protected, `.xls`, `.xlsb` | Met | `test/unit/fixtures/invalid.test.ts`, `ooxml/zip.test.ts`, `ooxml/reader.test.ts`; `.xls` and other file types also refused by the command (integration) |
| File open in Excel (lock file) | Met | `ooxml/save.test.ts`; `gitSession.test.ts` (real repository, nothing staged) |
| Read-only file or no permission; disk full | Met | `ooxml/save.test.ts` (injected `EACCES`, `ENOSPC`); `mergeService.test.ts` for the backup path |
| File too large | Met | `ooxml/zip.test.ts` (entry count, size, ratio, zip bomb fixture) |
| Merge aborted or index changed during the session | Met | `git.test.ts`; `gitSession.test.ts` (aborted merge refuses, file untouched) |
| File changed on disk | Met | `save.test.ts`, `mergeService.test.ts`, `gitSession.test.ts` |
| Worker crash | Met | `rpc.test.ts` (injected crash, pending calls rejected, reported once, new worker next load) |
| Webview crash | Not met | The webview is stateless and re-requests its snapshot when it becomes visible, but there is no event to detect a crash and nothing tests it |
| A failed operation leaves workbook, git index and session as they were | Met, one named exception | Tested per failure. Exception: if `git add` fails after the file was written, the error says files changed (`EMR0605`) and the file is on disk |
| `withProgress`, cancellable; cancel leaves no partial files | Partly | Accept Merge save is cancellable and leaves no temporary file (`mergeService.test.ts`, `save.test.ts`). Loading the three workbooks and reading git show progress but cannot be cancelled |

## 3. VS Code behaviour

| Requirement | Status | Evidence |
| --- | --- | --- |
| `CustomEditorProvider`: dirty marker, close prompt, hot-exit recovery | Partly | Dirty marker, Ctrl+S draft and restore are integration-tested. Hot-exit backup ran in the integration run and a bug it exposed was fixed, but no assertion covers it |
| Save stores a draft; only Accept Merge writes the workbook and stages | Met | integration `mergeWindow.test.ts`, `gitConflict.test.ts` |
| Untrusted and virtual workspaces declared unsupported with a reason; `extensionKind` workspace | Met | `package.json` `capabilities`, `extensionKind`; strings in `package.nls.json` |
| Lazy activation; dispose every listener, worker and watcher | Met | no `activationEvents` (commands and the custom editor activate it); document disposal terminates the worker and deletes temporary copies (`rpc.test.ts`, `files.test.ts`) |
| Multi-root, several repositories | Partly | Conflicts are listed across every open repository and each file has its own window. Not tested with more than one repository or root |
| Remote SSH, WSL, dev containers | Not met | Git and file work run where the extension runs, which is correct. **Open in Excel** copies the file there and `openExternal` opens it on the UI machine, so it fails |
| `vscode.l10n` for user-facing text | Met | one catalog (`shared/strings.ts`); `l10n/bundle.l10n.json` is generated and a test keeps it in step. Only English exists |
| Keyboard | Met | every control is a button, menu item or separator reachable by Tab; F7, Shift+F7, Ctrl+Z, Ctrl+Y; menus use arrow keys and Escape (`test/webview/app.test.tsx`) |
| Screen readers | Partly | roles, labels, live region, text markers `+` and `~` tested in jsdom. Never run with a real screen reader |
| High contrast | Met | own palette that always wins over the override; every diff colour pair is at least 4.5:1 in four palettes (`test/webview/units.test.ts`); rendered and inspected in a browser |

## 4. Data protection

| Requirement | Status | Evidence |
| --- | --- | --- |
| No telemetry, no network calls | Met | no network API is imported; the webview CSP is `default-src 'none'`; `npm run release-check` scans the bundles |
| Log to a `LogOutputChannel`; never log cell values, formulas or credentials | Met | `describeErrorForLog` withholds messages of unknown errors; the worker withholds them across the boundary (`rpc.test.ts`); git stderr is never copied (`git.test.ts`); drafts hold ids and actions only (`mergeService.test.ts`, integration) |
| Backups, drafts and Open in Excel copies in extension storage, outside the repository | Met | `files.test.ts`, `gitSession.test.ts` (backup path is outside the repository) |
| Delete temporary copies when the session ends; purge stale ones | Met | `files.test.ts` |
| Document retention; commands to restore and purge | Met | README "Privacy and data", `TROUBLESHOOTING.md`; Restore Backup, Delete All Backups, Delete All Saved Drafts (integration) |

## 5. Quality gates

| Requirement | Status | Evidence |
| --- | --- | --- |
| Failure injection for every section 2 case; cancel paths for every confirmation | Met except the section 2 gaps | see section 2; controller tests cover cancel for every prompt |
| At least 90% branch coverage for `engine` and `ooxml` | Met | 92.22% and 90.39%; the gate is enforced by `vitest.config.mts` |
| CI builds, lints, tests and packages on Windows, macOS and Linux | Not met | `.github/workflows/ci.yml` is written (build, lint, test, integration, audit, package, release check, licence list) but has never run: the repository has no remote |
| `npm audit`: no unresolved high or critical findings | Met | `npm audit --audit-level=high` passes. 4 moderate findings in `glob` and `minimatch`, pulled in by `mocha`, a development dependency that is not shipped. `npm audit --omit=dev` reports 0 |
| Third-party licence list | Met | `THIRD-PARTY-LICENSES.md`, generated by `npm run licenses`; bundled packages are `fflate`, `react`, `react-dom`, `scheduler` (all MIT); a test checks it lists them; CI fails if it is stale |
| `.vsix` has no secrets, source maps with local paths, test fixtures or dev files | Met | `npm run release-check` on the real package (14 files, 161 KB); the check's rules each have a negative test (`test/unit/release/release.test.ts`). The first version of the local-path rule missed escaped backslashes; the test caught it and it is fixed |
| README, CHANGELOG, known limitations, troubleshooting guide, `docs/RELEASE-CHECKLIST.md` | Met | `README.md`, `CHANGELOG.md`, `TROUBLESHOOTING.md` (all in the `.vsix`), this file |

## 6. Open gaps, in the order I would close them

1. **Run CI on Windows, macOS and Linux (not met).** Needs a remote repository. Nothing has been run on macOS or
   Linux: paths, case sensitivity, file permissions (`0o444` copies), and the git tests are unverified there.
2. **`repository` field in `package.json` (not met).** The URL is not known. `vsce` warns, and refuses relative
   links in the README without it, so the README uses plain file names. Supply the URL, then the links can be real.
3. **Open in Excel in Remote SSH, WSL and dev containers (not met).** Needs a decision: disable the command in remote
   windows with a clear message, or read the bytes in the UI side and write the copy there.
4. **Webview crash (not met).** Add detection (for example a heartbeat from the webview) or document it as
   accepted.
5. **Cancel for loading and git reads (partly).** Add a cancellable progress and abort the worker request.
6. **Real Git LFS (partly).** Test once against a real LFS repository.
7. **Real screen reader (partly).** Test with NVDA or Narrator.
8. **Several repositories or roots, hot-exit backup (partly).** Add an integration test each.
9. **Accepting a merge leaves the window open (usability).** Close it or show "resolved".
10. **Very large unfolded sheets (performance).** Unfolding 50,000 rows sends about 27 MB per update; needs a delta
    protocol. Loading three 50,000-row workbooks takes about 7 s in the worker.
11. **Blocking policy.** Any incoming change outside the cell data blocks Accept Merge (the chosen policy). Expect
    real users to hit it; review with the client whether some categories (for example column widths) may be merged.
12. **Only English strings.** The mechanism is in place; no translations exist.
13. **The development command and session files ship in the `.vsix`.** Hidden outside development mode; remove for
    the client build if you prefer.

## 7. Commands that produced this evidence

```sh
npm run build && npm run lint && npm test      # 716 tests, coverage gate
npm run test:integration                        # 17 tests in VS Code 1.150.0
npm audit --audit-level=high && npm audit --omit=dev
npm run licenses                                # then confirm no diff in THIRD-PARTY-LICENSES.md
npm run package && npm run release-check
```
