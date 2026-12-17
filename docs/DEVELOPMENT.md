# Development

Contributor notes for SheetWeave. This file is not part of the published extension.

Requires Node.js 22.12 or later and git.

```sh
npm ci
npm run build             # type-check and bundle to dist/
npm run lint
npm test                  # unit tests with coverage
npm run test:integration  # launches VS Code 1.150.0 with the extension
npm run fixtures          # writes test workbooks to test/fixtures/generated/
npm run sample-repo       # writes a conflicted git repository to samples/conflicted-repo/
npm run merged            # merges every fixture with each action into test/fixtures/generated/merged/
npm run l10n              # regenerates l10n/bundle.l10n.json after changing a string in src/shared/strings.ts
npm run package           # builds sheetweave.vsix
npm run release-check     # checks sheetweave.vsix against the release rules
```

`npm run sample-repo -- --mode rebase` (or `cherry-pick`, `stash-pop`, or `--all`) creates repositories left
conflicted by other git operations.

On Windows with Excel installed, `scripts/verify-fixtures-excel.ps1` opens every generated workbook in
Excel with macros force-disabled and checks it loads without repair. `scripts/verify-merged-excel.ps1` does the
same for the merged workbooks and compares every cell with the merge result.

## Opening a fixture without git

Running the extension from a source checkout (Extension Development Host) registers the command
`sheetWeave.openFixtureSession`. It is not contributed in `package.json`, so it never appears in the Command Palette or
on the Marketplace page; run it from a keybinding or a script with `vscode.commands.executeCommand`. A merge session
file named `*.sheetweave.json` opens directly in the merge window.

## Marketplace page

- The **Details** tab renders `README.md`. Its screenshots live in `images/` and are served from the public GitHub
  repository, so push them before publishing. Only `images/icon.png` is bundled in the `.vsix`.
- The **Features** tab is generated from `contributes` in `package.json` (commands, settings, custom editors).
- Retake the screenshots after UI changes: run the extension against `npm run sample-repo`, open
  **SheetWeave: Resolve Excel Conflict** on `sales-report.xlsx`, and crop VS Code's title bar.

Design: [ARCHITECTURE.md](ARCHITECTURE.md).
