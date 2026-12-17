import * as vscode from 'vscode';
import { createGitRunner, WORKBOOK_EXTENSIONS, type GitRunner } from '../git';
import { ErrorCodes, ExcelMergeError } from '../shared/errors';
import type { Translate } from '../shared/strings';

/**
 * The slice of the built-in Git extension's API that this extension uses. The API ships with VS Code
 * (`extensions/git/src/api/git.d.ts`) and is not part of `@types/vscode`, so the shape is declared
 * here; the integration tests check it against the real extension.
 */
interface GitChange {
  readonly uri: vscode.Uri;
}

interface GitRepository {
  readonly rootUri: vscode.Uri;
  readonly state: { readonly mergeChanges: readonly GitChange[] };
}

export interface GitApi {
  readonly git: { readonly path: string };
  readonly repositories: readonly GitRepository[];
  openRepository(root: vscode.Uri): Promise<GitRepository | null>;
}

interface GitExtension {
  readonly enabled: boolean;
  getAPI(version: 1): GitApi;
}

function disabled(t: Translate, cause?: unknown): ExcelMergeError {
  return new ExcelMergeError(ErrorCodes.gitDisabled, t('host.error.gitDisabled'), { filesChanged: false, nextStep: t('host.error.gitDisabled.next'), retryable: true, cause });
}

/** The built-in Git extension's API, or a typed error when the extension is disabled or missing. */
export async function loadGitApi(t: Translate): Promise<GitApi> {
  const extension = vscode.extensions.getExtension<GitExtension>('vscode.git');
  if (extension === undefined) {
    throw disabled(t);
  }
  try {
    const exports = extension.isActive ? extension.exports : await extension.activate();
    if (!exports.enabled) {
      throw disabled(t);
    }
    return exports.getAPI(1);
  } catch (error: unknown) {
    throw error instanceof ExcelMergeError ? error : disabled(t, error);
  }
}

export interface WorkbookConflict {
  readonly uri: vscode.Uri;
  readonly repository: vscode.Uri;
}

/** Conflicted `.xlsx` and `.xlsm` files in every open repository (the "Merge Changes" group). */
export function conflictedWorkbooks(api: GitApi): WorkbookConflict[] {
  return api.repositories.flatMap((repository) =>
    repository.state.mergeChanges
      .filter((change) => WORKBOOK_EXTENSIONS.some((extension) => change.uri.fsPath.toLowerCase().endsWith(extension)))
      .map((change) => ({ uri: change.uri, repository: repository.rootUri })),
  );
}

/** A runner that uses the git VS Code uses (`git.path`), looked up when each command runs. */
export function createConfiguredRunner(t: Translate): GitRunner {
  const resolve = async (): Promise<string> => {
    try {
      return (await loadGitApi(t)).git.path;
    } catch {
      // The Git extension is off; fall back to the setting and then to git on PATH, so a file given to the command still opens.
      const configured = vscode.workspace.getConfiguration('git').get<string | string[]>('path');
      const first = Array.isArray(configured) ? configured[0] : configured;
      return first !== undefined && first !== '' ? first : 'git';
    }
  };
  return { run: async (cwd, args) => createGitRunner(await resolve()).run(cwd, args) };
}
