import { describe, expect, it, vi } from 'vitest';
import { createErrorBoundary, type BoundaryDependencies } from '../../../src/host/errorBoundary';
import { ErrorCodes, ExcelMergeError } from '../../../src/shared/errors';

function harness(choice?: string) {
  const logged: string[] = [];
  const shown: { message: string; actions: readonly string[] }[] = [];
  const showLog = vi.fn();
  const deps: BoundaryDependencies = {
    log: { error: (message) => logged.push(message) },
    localise: (message, ...args) => message.replace(/\{(\d+)\}/g, (_, index: string) => args[Number(index)] ?? ''),
    showError: (message, actions) => {
      shown.push({ message, actions });
      return Promise.resolve(choice);
    },
    showLog,
  };
  return { boundary: createErrorBoundary(deps), logged, shown, showLog };
}

const readOnly = { operation: 'Show Log', mayModifyFiles: false };

describe('error boundary', () => {
  it('passes arguments through and stays silent on success', async () => {
    const { boundary, shown } = harness();
    const fn = vi.fn();
    await boundary.guard(readOnly, fn)('a', 1);
    expect(fn).toHaveBeenCalledWith('a', 1);
    expect(shown).toEqual([]);
  });

  it('reports unknown errors without logging their message text', async () => {
    const { boundary, logged, shown } = harness();
    await boundary.guard(readOnly, () => {
      throw new Error('cell value SECRET-42');
    })();
    expect(logged.join('\n')).not.toContain('SECRET-42');
    expect(logged[0]).toContain('Error (message withheld)');
    expect(shown).toEqual([
      {
        message: 'Show Log failed because of an unexpected error. No files were changed. Open the log for details.',
        actions: ['Show Log'],
      },
    ]);
  });

  it('warns that files may need checking when the operation can write', async () => {
    const { boundary, shown } = harness();
    await boundary.guard({ operation: 'Complete Merge', mayModifyFiles: true }, () => Promise.reject(new Error('x')))();
    expect(shown[0]?.message).toContain('Check the workbook before continuing.');
  });

  it('uses the typed error message, file state and next step', async () => {
    const { boundary, shown, logged } = harness();
    const error = new ExcelMergeError(ErrorCodes.unexpected, 'The workbook could not be read.', {
      filesChanged: false,
      nextStep: 'Close it in Excel and try again.',
    });
    await boundary.guard(readOnly, () => Promise.reject(error))();
    expect(shown[0]?.message).toBe(
      'The workbook could not be read. Your files were not changed. Close it in Excel and try again.',
    );
    expect(logged[0]).toContain('EMR0000 ExcelMergeError: The workbook could not be read.');
  });

  it('says files may have changed when the error says so', async () => {
    const { boundary, shown } = harness();
    const error = new ExcelMergeError(ErrorCodes.unexpected, 'Write failed.', {
      filesChanged: true,
      nextStep: 'Restore the backup.',
    });
    await boundary.guard(readOnly, () => Promise.reject(error))();
    expect(shown[0]?.message).toBe('Write failed. Some files may have changed. Restore the backup.');
  });

  it('opens the log when the user picks Show Log', async () => {
    const { boundary, showLog } = harness('Show Log');
    await boundary.guard(readOnly, () => Promise.reject(new Error('x')))();
    expect(showLog).toHaveBeenCalledOnce();
  });

  it('offers Retry for retryable errors and re-runs the operation', async () => {
    let attempts = 0;
    const shown: (readonly string[])[] = [];
    const boundary = createErrorBoundary({
      log: { error: vi.fn() },
      localise: (message) => message,
      showError: (_message, actions) => {
        shown.push(actions);
        return Promise.resolve(attempts === 1 ? 'Retry' : undefined);
      },
      showLog: vi.fn(),
    });
    await boundary.guard(readOnly, () => {
      attempts += 1;
      if (attempts === 1) {
        throw new ExcelMergeError(ErrorCodes.unexpected, 'Busy.', {
          filesChanged: false,
          nextStep: 'Retry.',
          retryable: true,
        });
      }
    })();
    expect(attempts).toBe(2);
    expect(shown).toEqual([['Retry', 'Show Log']]);
  });

  it('does not stack identical notifications that are still visible', async () => {
    const shown: string[] = [];
    let release: (value: undefined) => void = () => undefined;
    const pending = new Promise<undefined>((resolve) => {
      release = resolve;
    });
    const boundary = createErrorBoundary({
      log: { error: vi.fn() },
      localise: (message) => message,
      showError: (message) => {
        shown.push(message);
        return shown.length === 1 ? pending : Promise.resolve(undefined);
      },
      showLog: vi.fn(),
    });
    const failing = boundary.guard(readOnly, () => Promise.reject(new Error('x')));
    const first = failing();
    await failing();
    expect(shown).toHaveLength(1);
    release(undefined);
    await first;
    await failing();
    expect(shown).toHaveLength(2);
  });

  it('never rejects even when showing the notification fails', async () => {
    const logged: string[] = [];
    const boundary = createErrorBoundary({
      log: { error: (message) => logged.push(message) },
      localise: (message) => message,
      showError: () => Promise.reject(new TypeError('ui gone')),
      showLog: vi.fn(),
    });
    await expect(boundary.guard(readOnly, () => Promise.reject(new Error('x')))()).resolves.toBeUndefined();
    expect(logged[1]).toContain('Could not report a failure: TypeError (message withheld)');
  });

  it('describes non-Error throws', async () => {
    const { boundary, logged } = harness();
    await boundary.guard(readOnly, () => {
      // eslint-disable-next-line @typescript-eslint/only-throw-error -- verifying non-Error throws are handled
      throw 'plain string';
    })();
    expect(logged[0]).toContain('Non-error value thrown: string');
  });
});
