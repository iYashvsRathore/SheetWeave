import * as vscode from 'vscode';
import type { ErrorBoundary } from './errorBoundary';
import type { MergeEditorProvider } from './mergeEditor';
import { translate } from './mergeEditor';
import { resolveExcelConflict } from './resolveCommand';

export const OPEN_WITH_VIEW_TYPE = 'sheetWeave.openWith';

class WorkbookDocument implements vscode.CustomDocument {
  constructor(readonly uri: vscode.Uri) {}
  dispose(): void {
    // Nothing is held: the workbook is only read later, from git, by the merge window.
  }
}

/**
 * Lists SheetWeave under "Open With..." for .xlsx and .xlsm files. Choosing it runs Resolve Excel
 * Conflict, which reads the three versions from git, then closes this placeholder tab. If the merge
 * window could not open, the failure is reported and the file reopens in its normal editor.
 */
export class OpenWithProvider implements vscode.CustomReadonlyEditorProvider<WorkbookDocument> {
  constructor(
    private readonly merge: MergeEditorProvider,
    private readonly boundary: ErrorBoundary,
  ) {}

  openCustomDocument(uri: vscode.Uri): WorkbookDocument {
    return new WorkbookDocument(uri);
  }

  resolveCustomEditor(document: WorkbookDocument, panel: vscode.WebviewPanel): void {
    const text = translate('host.openWith.opening');
    panel.webview.html = `<!DOCTYPE html><html><head><meta charset="UTF-8"><meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src 'unsafe-inline';"></head><body style="font-family:var(--vscode-font-family);color:var(--vscode-foreground);padding:2em">${text}</body></html>`;
    void this.redirect(document.uri, panel);
  }

  private async redirect(uri: vscode.Uri, panel: vscode.WebviewPanel): Promise<void> {
    let failure: { readonly error: unknown } | undefined;
    try {
      await resolveExcelConflict(this.merge, uri);
    } catch (error: unknown) {
      failure = { error };
    }
    panel.dispose();
    if (failure === undefined) {
      return;
    }
    // Reported without waiting: the boundary's promise settles only when the notification is dismissed.
    let reported = false;
    void this.boundary.guard({ operation: translate('host.openWindow'), mayModifyFiles: false }, () => {
      if (!reported) {
        reported = true;
        throw failure.error;
      }
      return resolveExcelConflict(this.merge, uri);
    })();
    await vscode.commands.executeCommand('vscode.openWith', uri, 'default');
  }
}
