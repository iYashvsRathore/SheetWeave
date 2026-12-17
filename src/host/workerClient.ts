import { Worker } from 'node:worker_threads';
import type { ExcelMergeError } from '../shared/errors';
import { createServiceProxy, deserialiseError, workerFailure, type RpcRequest, type RpcResponse, type ServiceApi } from './rpc';

/** Transport to the worker thread. `Worker` satisfies it; tests supply a fake that fails on demand. */
export interface WorkerLike {
  postMessage(value: unknown): void;
  on(event: 'message', listener: (value: unknown) => void): unknown;
  on(event: 'error', listener: (error: Error) => void): unknown;
  on(event: 'exit', listener: (code: number) => void): unknown;
  terminate(): Promise<number>;
}

export interface WorkerService extends ServiceApi {
  /** Called once when the worker crashes, fails to start or exits unexpectedly. */
  onDidFail(listener: (error: ExcelMergeError) => void): void;
}

interface Pending {
  resolve(value: unknown): void;
  reject(error: unknown): void;
}

export function createWorkerService(create: () => WorkerLike): WorkerService {
  const pending = new Map<number, Pending>();
  const listeners: ((error: ExcelMergeError) => void)[] = [];
  let failure: ExcelMergeError | undefined;
  let disposed = false;
  let next = 1;
  let worker: WorkerLike | undefined;

  const fail = (message: string): void => {
    if (failure !== undefined || disposed) {
      return;
    }
    failure = workerFailure(message, 'Reopen the merge window or choose Refresh. If it keeps happening, show the log.');
    const error = failure;
    for (const entry of pending.values()) {
      entry.reject(error);
    }
    pending.clear();
    for (const listener of listeners) {
      listener(error);
    }
  };

  try {
    worker = create();
    worker.on('message', (value) => {
      const response = value as RpcResponse;
      const entry = pending.get(response.id);
      if (entry === undefined) {
        return;
      }
      pending.delete(response.id);
      if (response.ok) {
        entry.resolve(response.value);
      } else {
        entry.reject(deserialiseError(response.error));
      }
    });
    worker.on('error', () => {
      // The error text can quote workbook content, so only the fact is reported.
      fail('The worker that compares the workbooks stopped because of an error.');
    });
    worker.on('exit', () => {
      fail('The worker that compares the workbooks stopped unexpectedly.');
    });
  } catch {
    failure = workerFailure('The worker that compares the workbooks could not be started.', 'Reinstall the extension. If it keeps happening, show the log.');
  }

  const proxy = createServiceProxy((method, args) => {
    const target = worker;
    if (failure !== undefined || target === undefined) {
      return Promise.reject(failure ?? workerFailure('The worker that compares the workbooks is not running.', 'Reopen the merge window.'));
    }
    const id = next++;
    const request: RpcRequest = { id, method, args };
    return new Promise((resolve, reject) => {
      pending.set(id, { resolve, reject });
      try {
        target.postMessage(request);
      } catch {
        pending.delete(id);
        reject(workerFailure('The request could not be sent to the worker.', 'Reopen the merge window.'));
      }
    });
  });

  return {
    ...proxy,
    dispose: () => {
      disposed = true;
      for (const entry of pending.values()) {
        entry.reject(workerFailure('The merge window was closed.', 'Open it again.'));
      }
      pending.clear();
      void worker?.terminate();
    },
    onDidFail: (listener) => {
      if (failure !== undefined) {
        listener(failure);
      } else {
        listeners.push(listener);
      }
    },
  };
}

export function createNodeWorkerService(workerFile: string): WorkerService {
  return createWorkerService(() => new Worker(workerFile));
}
