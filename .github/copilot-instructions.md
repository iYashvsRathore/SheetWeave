# Excel Merge Resolver: standing rules

This repository builds a VS Code extension that resolves git merge conflicts in Excel workbooks.
The full specification is in `.github/skills/build-excel-merge/spec.md`.

- Never silently lose workbook data. If something cannot be merged safely, block and say why.
- TypeScript strict mode. No `any` without a comment explaining why.
- `src/engine` has no imports from `vscode`, the file system or the webview.
- Call git with `execFile` and an argument array. Never build a shell string.
- Check library and VS Code APIs against installed type definitions. Do not invent them.
- Do not add a dependency without stating its purpose and license.
- No stubs, TODO placeholders or skipped tests presented as finished work.
- Never say something passes unless you ran the command and saw it pass.
- Update `docs/PROGRESS.md` at the end of every phase.
- This ships to a client. Follow `.github/skills/build-excel-merge/production-standards.md`.
- Confirm consequential user actions, and give visible feedback for every action.
- Every failure is caught, explained to the user and leaves their files unchanged.
