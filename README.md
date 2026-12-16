# Excel Merge Resolver

A VS Code extension for resolving git merge conflicts in Excel workbooks (`.xlsx`, `.xlsm`) sheet by sheet
and row by row.

> **Status: in development (phase 2 of 6).** The extension currently activates and provides only the
> **Excel Merge: Show Log** command. The diff and merge engine (`src/engine`) is implemented and tested,
> but it is not wired into the extension yet: reading and writing workbooks, and the merge window,
> come in later phases. See `docs/PROGRESS.md`.

## Development

Requires Node.js 22.12 or later and git.

```sh
npm ci
npm run build             # type-check and bundle to dist/
npm run lint
npm test                  # unit tests with coverage
npm run test:integration  # launches VS Code 1.150.0 with the extension
npm run fixtures          # writes test workbooks to test/fixtures/generated/
npm run sample-repo       # writes a conflicted git repository to samples/conflicted-repo/
```

`npm run sample-repo -- --mode rebase` (or `cherry-pick`, `stash-pop`, or `--all`) creates repositories left
conflicted by other git operations.

On Windows with Excel installed, `scripts/verify-fixtures-excel.ps1` opens every generated workbook in
Excel with macros force-disabled and checks it loads without repair.

Design: `docs/ARCHITECTURE.md`.

## License

MIT. See the `LICENSE` file.
