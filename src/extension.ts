import * as vscode from 'vscode';
import { createErrorBoundary } from './host/errorBoundary';

export const LOG_CHANNEL_NAME = 'Excel Merge Resolver';

export function activate(context: vscode.ExtensionContext): void {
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

  context.subscriptions.push(
    vscode.commands.registerCommand(
      'excelMerge.showLog',
      boundary.guard({ operation: vscode.l10n.t('Show Log'), mayModifyFiles: false }, () => {
        log.show(true);
      }),
    ),
  );

  log.info('Activated');
}
