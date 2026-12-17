import * as path from 'node:path';
import * as vscode from 'vscode';
import { createErrorBoundary } from './host/errorBoundary';
import { createFixtureSession, listFixtureScenarios } from './host/fixtureSession';
import { createConfiguredRunner } from './host/gitApi';
import { deleteDraftsCommand, purgeBackupsCommand, restoreBackupCommand } from './host/maintenance';
import { MERGE_VIEW_TYPE, MergeEditorProvider, translate } from './host/mergeEditor';
import { OPEN_WITH_VIEW_TYPE, OpenWithProvider } from './host/openWithProvider';
import { resolveExcelConflict } from './host/resolveCommand';
import { TemporaryCopies } from './host/temporaryCopies';

export const LOG_CHANNEL_NAME = 'SheetWeave';

const STALE_COPY_AGE_MS = 24 * 60 * 60 * 1000;

/** What the integration tests can reach. Not a public API. */
export interface TestHooks {
  readonly provider: MergeEditorProvider;
}

export function activate(context: vscode.ExtensionContext): TestHooks {
  const log = vscode.window.createOutputChannel(LOG_CHANNEL_NAME, { log: true });
  context.subscriptions.push(log);

  const boundary = createErrorBoundary({
    log,
    localise: (message, ...args) => vscode.l10n.t(message, ...args),
    showError: (message, actions) => vscode.window.showErrorMessage(message, ...actions),
    showLog: () => {
      log.show(true);
    },
  });

  const provider = new MergeEditorProvider({ context, log, boundary, git: () => createConfiguredRunner(translate) });
  const storage = context.globalStorageUri.fsPath;
  const command = (id: string, operation: string, mayModifyFiles: boolean, run: (...args: unknown[]) => unknown): vscode.Disposable =>
    vscode.commands.registerCommand(id, boundary.guard({ operation, mayModifyFiles }, run));
  context.subscriptions.push(
    provider,
    vscode.window.registerCustomEditorProvider(MERGE_VIEW_TYPE, provider, { supportsMultipleEditorsPerDocument: true }),
    vscode.window.registerCustomEditorProvider(OPEN_WITH_VIEW_TYPE, new OpenWithProvider(provider, boundary), { supportsMultipleEditorsPerDocument: true }),
    vscode.commands.registerCommand(
      'sheetWeave.showLog',
      boundary.guard({ operation: vscode.l10n.t('Show Log'), mayModifyFiles: false }, () => {
        log.show(true);
      }),
    ),
    command('sheetWeave.resolveConflict', translate('host.openWindow'), false, (argument) => resolveExcelConflict(provider, argument)),
    command('sheetWeave.restoreBackup', vscode.l10n.t('Restore Backup'), true, () => restoreBackupCommand(storage)),
    command('sheetWeave.purgeBackups', vscode.l10n.t('Delete Backups'), true, () => purgeBackupsCommand(storage)),
    command('sheetWeave.deleteDrafts', vscode.l10n.t('Delete Drafts'), true, () => deleteDraftsCommand(storage)),
  );

  // Development-only: not contributed in package.json, so it never appears in the Command Palette or on the Marketplace page.
  if (context.extensionMode !== vscode.ExtensionMode.Production) {
    context.subscriptions.push(
      vscode.commands.registerCommand(
        'sheetWeave.openFixtureSession',
        boundary.guard({ operation: vscode.l10n.t('Open Fixture Session'), mayModifyFiles: false }, async () => {
          const root = context.asAbsolutePath(path.join('test', 'fixtures', 'generated'));
          const scenarios = await listFixtureScenarios(root, translate);
          const picked = await vscode.window.showQuickPick(
            scenarios.map((scenario) => ({ label: scenario.id, detail: scenario.description, scenario })),
            { title: translate('host.dev.pick'), matchOnDetail: true },
          );
          if (picked === undefined) {
            return;
          }
          const file = await createFixtureSession(picked.scenario, root, path.join(context.globalStorageUri.fsPath, 'fixture-sessions'));
          await vscode.commands.executeCommand('vscode.openWith', vscode.Uri.file(file), MERGE_VIEW_TYPE);
        }),
      ),
    );
  }

  // Copies left by a session that ended abnormally. Recent ones may belong to another window.
  TemporaryCopies.purgeStale(path.join(context.globalStorageUri.fsPath, 'open-in-excel'), STALE_COPY_AGE_MS).catch((error: unknown) => {
    log.warn(`Could not remove old temporary copies: ${error instanceof Error ? error.name : 'unknown error'}`);
  });

  log.info('Activated');
  return { provider };
}
