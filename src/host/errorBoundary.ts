import { describeErrorForLog, ExcelMergeError } from '../shared/errors';

/**
 * The single error boundary that wraps every command, message handler and provider method.
 * It has no VS Code import so it can be unit tested; the host supplies the UI adapters.
 */

export interface BoundaryLog {
  error(message: string): void;
}

/** Formats a localised string with `{0}` style placeholders (vscode.l10n.t in production). */
export type Localise = (message: string, ...args: string[]) => string;

export interface BoundaryDependencies {
  readonly log: BoundaryLog;
  readonly localise: Localise;
  /** Shows an error notification and resolves to the chosen action label, if any. */
  showError(message: string, actions: readonly string[]): PromiseLike<string | undefined>;
  showLog(): void;
}

export interface GuardOptions {
  /** Human-readable name of the operation, used in the generic failure message. */
  readonly operation: string;
  /** True when the operation can write files, the git index or session state. */
  readonly mayModifyFiles: boolean;
}

export interface ErrorBoundary {
  guard<A extends unknown[]>(options: GuardOptions, fn: (...args: A) => unknown): (...args: A) => Promise<void>;
}

export function createErrorBoundary(deps: BoundaryDependencies): ErrorBoundary {
  const visibleMessages = new Set<string>();

  const report = async (options: GuardOptions, error: unknown, retry: () => Promise<void>): Promise<void> => {
    deps.log.error(`${options.operation} failed: ${describeErrorForLog(error)}`);

    const message = userMessage(deps.localise, options, error);
    // Do not stack identical notifications while one is still on screen.
    if (visibleMessages.has(message)) {
      return;
    }
    const showLogLabel = deps.localise('Show Log');
    const retryLabel = deps.localise('Retry');
    const actions = error instanceof ExcelMergeError && error.retryable ? [retryLabel, showLogLabel] : [showLogLabel];

    visibleMessages.add(message);
    let choice: string | undefined;
    try {
      choice = await deps.showError(message, actions);
    } finally {
      visibleMessages.delete(message);
    }
    if (choice === showLogLabel) {
      deps.showLog();
    } else if (choice === retryLabel) {
      await retry();
    }
  };

  return {
    guard<A extends unknown[]>(options: GuardOptions, fn: (...args: A) => unknown) {
      const run = async (...args: A): Promise<void> => {
        try {
          await fn(...args);
        } catch (error: unknown) {
          try {
            await report(options, error, () => run(...args));
          } catch (reportError: unknown) {
            // Last resort: the notification itself failed. Never let a rejection escape.
            deps.log.error(`Could not report a failure: ${describeErrorForLog(reportError)}`);
          }
        }
      };
      return run;
    },
  };
}

function userMessage(localise: Localise, options: GuardOptions, error: unknown): string {
  if (error instanceof ExcelMergeError) {
    const changed = error.filesChanged
      ? localise('Some files may have changed.')
      : localise('Your files were not changed.');
    return `${error.message} ${changed} ${error.nextStep}`;
  }
  const changed = options.mayModifyFiles
    ? localise('Check the workbook before continuing.')
    : localise('No files were changed.');
  return `${localise('{0} failed because of an unexpected error.', options.operation)} ${changed} ${localise(
    'Open the log for details.',
  )}`;
}
