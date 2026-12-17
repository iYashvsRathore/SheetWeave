import { describe, expect, it, vi } from 'vitest';
import { createLocalClient, ServiceHost, serialiseError, deserialiseError, type RpcRequest, type RpcResponse } from '../../../src/host/rpc';
import { createWorkerService, type WorkerLike } from '../../../src/host/workerClient';
import { ErrorCodes, ExcelMergeError } from '../../../src/shared/errors';
import { STRINGS } from '../../../src/shared/strings';
import { scenarioInputs } from './fixtures';

const options = { autoMergeOneSided: false };

describe('ServiceHost', () => {
  it('loads a session and answers requests', async () => {
    const host = new ServiceHost();
    const loaded = await host.handle({ id: 1, method: 'load', args: [scenarioInputs('three-sheets'), options, { ...STRINGS }] });
    expect(loaded).toMatchObject({ id: 1, ok: true });
    const answer = await host.handle({ id: 2, method: 'openOptions', args: [] });
    expect(answer).toMatchObject({ ok: true, value: { incoming: true, current: true, result: true } });
  });

  it('refuses requests before a session is loaded, and methods it does not expose', async () => {
    const host = new ServiceHost();
    expect(await host.handle({ id: 1, method: 'snapshot', args: [] })).toMatchObject({ ok: false, error: { code: ErrorCodes.workerFailed } });
    await host.handle({ id: 2, method: 'load', args: [scenarioInputs('three-sheets'), options, {}] });
    expect(await host.handle({ id: 3, method: 'constructor', args: [] })).toMatchObject({ ok: false, error: { code: ErrorCodes.workerFailed } });
    expect(await host.handle({ id: 4, method: 'inputs', args: [] })).toMatchObject({ ok: false });
  });

  it('keeps typed errors typed, and withholds the text of unknown errors, which may quote workbook content', async () => {
    const host = new ServiceHost();
    const corrupt = await host.handle({ id: 1, method: 'load', args: [{ ...scenarioInputs('three-sheets'), current: new Uint8Array([1, 2, 3]) }, options, {}] });
    expect(corrupt).toMatchObject({ ok: false, error: { code: ErrorCodes.notAWorkbook, filesChanged: false } });
    const unknown = await host.handle({ id: 2, method: 'load', args: [null, options, {}] });
    expect(unknown).toMatchObject({ ok: false, error: { code: undefined, message: '' } });
    const error = deserialiseError((unknown as Extract<RpcResponse, { ok: false }>).error);
    expect(error).not.toBeInstanceOf(ExcelMergeError);
    expect(error.message).toBe('The merge worker failed unexpectedly.');
  });

  it('serialises and restores every field of a typed error', () => {
    const original = new ExcelMergeError(ErrorCodes.fileLocked, 'Locked.', { filesChanged: false, nextStep: 'Close Excel.', retryable: true });
    const restored = deserialiseError(serialiseError(original));
    expect(restored).toBeInstanceOf(ExcelMergeError);
    expect(restored).toMatchObject({ code: ErrorCodes.fileLocked, message: 'Locked.', nextStep: 'Close Excel.', retryable: true, filesChanged: false });
  });

  it('cancel and dispose are accepted before and after a session exists', async () => {
    const host = new ServiceHost();
    expect(await host.handle({ id: 1, method: 'cancel', args: [] })).toMatchObject({ ok: true });
    await host.handle({ id: 2, method: 'load', args: [scenarioInputs('three-sheets'), options, {}] });
    expect(await host.handle({ id: 3, method: 'dispose', args: [] })).toMatchObject({ ok: true });
    expect(await host.handle({ id: 4, method: 'snapshot', args: [] })).toMatchObject({ ok: false });
  });
});

describe('local client', () => {
  it('rejects with the typed error the service threw', async () => {
    const client = createLocalClient();
    await client.load(scenarioInputs('three-sheets'), options, {});
    await expect(client.selectConflict('nope')).rejects.toMatchObject({ code: ErrorCodes.unknownConflict });
    client.cancel();
    client.dispose();
  });
});

/** A worker that runs a ServiceHost in-process, and can be made to fail. */
class FakeWorker implements WorkerLike {
  readonly host = new ServiceHost();
  readonly listeners: { message: ((v: unknown) => void)[]; error: ((e: Error) => void)[]; exit: ((c: number) => void)[] } = { message: [], error: [], exit: [] };
  terminated = false;
  silent = false;
  throwOnPost = false;

  postMessage(value: unknown): void {
    if (this.throwOnPost) {
      throw new Error('cannot clone');
    }
    if (this.silent) {
      return;
    }
    void this.host.handle(value as RpcRequest).then((response) => {
      for (const listener of this.listeners.message) {
        listener(response);
      }
    });
  }

  on(event: 'message' | 'error' | 'exit', listener: (value: never) => void): this {
    (this.listeners[event] as ((v: never) => void)[]).push(listener);
    return this;
  }

  terminate(): Promise<number> {
    this.terminated = true;
    return Promise.resolve(0);
  }
}

describe('worker service', () => {
  it('sends requests to the worker and returns its answers', async () => {
    const worker = new FakeWorker();
    const service = createWorkerService(() => worker);
    const snapshot = await service.load(scenarioInputs('three-sheets'), options, {});
    expect(snapshot.total).toBe(7);
    expect((await service.resolve(snapshot.conflicts[0]?.id ?? '', 'incoming')).snapshot.unresolved).toBe(6);
    await expect(service.selectConflict('nope')).rejects.toMatchObject({ code: ErrorCodes.unknownConflict });
    service.dispose();
    expect(worker.terminated).toBe(true);
  });

  it('rejects pending requests and reports once when the worker crashes', async () => {
    const worker = new FakeWorker();
    const service = createWorkerService(() => worker);
    await service.load(scenarioInputs('three-sheets'), options, {});
    const failures = vi.fn();
    service.onDidFail(failures);
    worker.silent = true;
    const pending = service.snapshot();
    for (const listener of worker.listeners.error) {
      listener(new Error('boom: secret cell value'));
    }
    for (const listener of worker.listeners.exit) {
      listener(1);
    }
    await expect(pending).rejects.toMatchObject({ code: ErrorCodes.workerFailed });
    expect(failures).toHaveBeenCalledTimes(1);
    const error = failures.mock.calls[0]?.[0] as ExcelMergeError;
    expect(error.message).not.toContain('secret');
    expect(error.retryable).toBe(true);
    await expect(service.snapshot()).rejects.toMatchObject({ code: ErrorCodes.workerFailed });
  });

  it('tells a late listener about a failure that already happened', () => {
    const worker = new FakeWorker();
    const service = createWorkerService(() => worker);
    for (const listener of worker.listeners.exit) {
      listener(1);
    }
    const late = vi.fn();
    service.onDidFail(late);
    expect(late).toHaveBeenCalledTimes(1);
  });

  it('reports a worker that cannot start', async () => {
    const service = createWorkerService(() => {
      throw new Error('no such file');
    });
    await expect(service.load(scenarioInputs('three-sheets'), options, {})).rejects.toMatchObject({ code: ErrorCodes.workerFailed });
    const listener = vi.fn();
    service.onDidFail(listener);
    expect(listener).toHaveBeenCalledTimes(1);
    service.dispose();
  });

  it('rejects when a request cannot be sent, and when the window closes while one is pending', async () => {
    const worker = new FakeWorker();
    const service = createWorkerService(() => worker);
    worker.throwOnPost = true;
    await expect(service.snapshot()).rejects.toMatchObject({ code: ErrorCodes.workerFailed });
    worker.throwOnPost = false;
    worker.silent = true;
    const pending = service.snapshot();
    service.dispose();
    await expect(pending).rejects.toMatchObject({ code: ErrorCodes.workerFailed });
    for (const listener of worker.listeners.exit) {
      listener(0);
    }
  });

  it('ignores an answer it did not ask for', () => {
    const worker = new FakeWorker();
    createWorkerService(() => worker);
    for (const listener of worker.listeners.message) {
      listener({ id: 999, ok: true, value: 1 });
    }
  });
});
