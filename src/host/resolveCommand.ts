import * as path from 'node:path';
import * as vscode from 'vscode';
import { ErrorCodes, ExcelMergeError } from '../shared/errors';
import { conflictedWorkbooks, loadGitApi } from './gitApi';
import { MERGE_VIEW_TYPE, translate, type MergeEditorProvider } from './mergeEditor';

/** The command's argument: a file (Explorer, Palette), a Source Control resource, or nothing. */
function uriOf(argument: unknown): vscode.Uri | undefined {
  if (argument instanceof vscode.Uri) {
    return argument;
  }
  if (typeof argument === 'object' && argument !== null && 'resourceUri' in argument && argument.resourceUri instanceof vscode.Uri) {
    return argument.resourceUri;
  }
  return undefined;
}

function checkWorkbook(uri: vscode.Uri): void {
  const t = translate;
  const extension = path.extname(uri.fsPath).toLowerCase();
  if (extension !== '.xlsx' && extension !== '.xlsm') {
    throw new ExcelMergeError(ErrorCodes.unsupportedFileType, t('host.error.fileType', path.basename(uri.fsPath)), { filesChanged: false, nextStep: t('host.error.fileType.next') });
  }
}

async function pickConflict(): Promise<vscode.Uri | undefined> {
  const t = translate;
  const found = conflictedWorkbooks(await loadGitApi(t));
  if (found.length === 0) {
    void vscode.window.showInformationMessage(t('host.noConflicts'));
    return undefined;
  }
  if (found.length === 1) {
    return found[0]?.uri;
  }
  const picked = await vscode.window.showQuickPick(
    found.map((conflict) => ({ label: path.basename(conflict.uri.fsPath), description: path.relative(conflict.repository.fsPath, path.dirname(conflict.uri.fsPath)), conflict })),
    { title: t('host.pickConflict'), matchOnDescription: true },
  );
  return picked?.conflict.uri;
}

/**
 * Resolve Excel Conflict: reads the three stages from git, then opens the merge window. Failures
 * (git missing, not a repository, not conflicted, LFS) are raised before anything opens.
 */
export async function resolveExcelConflict(provider: MergeEditorProvider, argument: unknown): Promise<void> {
  const uri = uriOf(argument) ?? (await pickConflict());
  if (uri === undefined) {
    return;
  }
  checkWorkbook(uri);
  const existing = [...provider.open].find((document) => document.uri.fsPath === uri.fsPath);
  if (existing === undefined) {
    await vscode.window.withProgress({ location: vscode.ProgressLocation.Window, title: translate('host.progress.git', path.basename(uri.fsPath)) }, () => provider.prepareGitConflict(uri));
  }
  await vscode.commands.executeCommand('vscode.openWith', uri, MERGE_VIEW_TYPE);
}
