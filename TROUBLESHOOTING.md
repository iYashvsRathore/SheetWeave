# Troubleshooting

Every message from the extension says what happened, whether your files were changed, and what to do next. Errors
carry a code (`EMRxxxx`); **SheetWeave: Show Log** opens the log, which records codes and the steps taken, never
cell values or formulas.

## Opening the merge window

| Message or code | Cause | What to do |
| --- | --- | --- |
| `EMR0600` git was not found | git is not installed, or not where VS Code looks | Install git, or set `git.path`, then retry |
| `EMR0601` built-in Git extension is disabled | The `vscode.git` extension or `git.enabled` is off | Enable both, then run the command again |
| `EMR0602` not inside a git repository | The workbook is outside any repository | Open the repository folder in VS Code |
| `EMR0603` has no merge conflict | The file is not listed under Merge Changes | Start the merge, or choose a conflicted workbook |
| `EMR0604` stored with Git LFS | LFS is not installed or the object is missing | Install Git LFS, run `git lfs pull`, retry |
| `EMR0607` not an `.xlsx` or `.xlsm` workbook | `.xls` and `.xlsb` are not supported | Resolve those files in Excel |
| `EMR0202` password-protected | Encrypted workbooks cannot be read | Remove the password in Excel, or resolve there |
| `EMR0200`, `EMR0201` not a workbook, or damaged | The version in git is corrupt | Check the file in git history; restore a good version |
| `EMR0205` too large | A size, entry or compression limit was hit (a protection against zip bombs) | Resolve in Excel |
| `EMR0208` unsupported structure | For example Strict Open XML | Save as a standard `.xlsx` in Excel |
| `EMR0500` worker stopped | The background reader failed | Reopen the window or choose Refresh; show the log if it repeats |

## Accept Merge

| Message or code | Cause | What to do |
| --- | --- | --- |
| "Accept Merge is blocked: …" (`EMR0300`) | The merge cannot be written without losing data. The message names the sheet, cell or part: for example incoming changed a chart, VBA, a defined name or column widths; a formula would refer to a removed cell; a kept row carries a note | Resolve that workbook in Excel, or choose a different resolution. Nothing was written |
| `EMR0400` open in Excel / in use | A lock file `~$name.xlsx` exists, or another program holds the file | Close the workbook in Excel, then Accept Merge again |
| `EMR0401` read-only or no permission | File or folder permissions | Fix the permissions or the read-only attribute |
| `EMR0402` disk full | No space for the temporary file or backup | Free space, retry |
| `EMR0403` changed on disk | The working file changed after the window read it | Choose Refresh, resolve again |
| `EMR0606` conflict changed in git | The merge was aborted, or the file was resolved elsewhere | Close the window; open it again if the file is still conflicted |
| `EMR0301` failed validation | The written file did not pass the read-back check | Nothing replaced your file. Show the log and resolve in Excel |
| `EMR0605` git could not stage | `git add` or `git rm` failed after the file was written | The merged file is on disk. Stage it yourself (`git add <file>`) |
| `EMR0405` cancelled | You cancelled the save | Nothing changed |

## Other codes

| Code | Meaning | What to do |
| --- | --- | --- |
| EMR0203, EMR0204 | .xls or .xlsb file | Resolve in Excel |
| EMR0206 | The workbook contains a DOCTYPE or entity, which is never processed | Resolve in Excel; the file may be hostile |
| EMR0207 | A part is not well-formed XML | The file is damaged; restore a good version |
| EMR0404 | Saving failed for another file-system reason | Retry; show the log |
| EMR0501 | The merge session file is not valid | Fix or regenerate it (development use) |
| EMR0502 | A workbook version could not be read from disk | Check the file exists and is readable |
| EMR0503 | The Open in Excel copy could not be written or opened | Check disk space and that a default app for Excel files is set |
| EMR0504 | A draft could not be read or written | The draft is ignored; resolve again. No workbook was changed |
| EMR0608 | A backup could not be listed, restored or removed | Check the extension's storage folder |
| EMR0000, EMR0100, EMR0101 | Unexpected internal error | Show the log and report the code |

## Other

- **The window says a file is not conflicted after Accept Merge.** Expected: it is resolved. Close the window.
- **Open in Excel does nothing in Remote SSH, WSL or a dev container.** The copy is made where the extension runs,
  not where Excel is. Use the extension in a local workspace.
- **A very large sheet is slow.** Keep "Show only changed rows" on.
- **My choices disappeared.** Ctrl+S saves a draft. A draft made for different versions of the workbook is ignored
  (the window says so). Refresh discards choices, after asking.
- **Undo a merge that was already written.** Run **Restore Backup of a Merged Workbook…**. It asks first, refuses
  while Excel has the file open, and does not stage the file.

## Where things are kept

Backups, drafts and Open in Excel copies are in the extension's storage folder (VS Code's global storage for
`IvsYashRathore.sheetweave`), outside your repository. Open in Excel copies are removed when the window
closes. Backups and drafts stay until you delete them with **Delete All Backups…** or **Delete All Saved Drafts…**.

## Reporting a problem

Include the error code, the extension version, the VS Code version and your operating system. Do not attach
workbooks or the log unless you are sure they contain nothing confidential.
