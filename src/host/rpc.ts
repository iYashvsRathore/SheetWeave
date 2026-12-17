import { ErrorCodes, ExcelMergeError, type ErrorCode } from '../shared/errors';
import { MergeService, type MergeInputs, type MergeOptions } from './mergeService';
import type { Snapshot } from '../shared/messages';

/**
 * The request protocol between the extension host and the worker thread that owns the merge
 * session. `ServiceHost` is the worker side; it has no thread import, so tests drive it directly.
 */

export const RPC_METHODS = [
  'snapshot',
  'scopeIds',
  'preview',
  'previewScope',
  'resolve',
  'applyScope',
  'revert',
  'reset',
  'resolutionsIn',
  'undo',
  'redo',
  'navigate',
  'selectSheet',
  'selectConflict',
  'setShowOnlyChanged',
  'toggleFold',
  'exportDraft',
  'importDraft',
  'openOptions',
  'openCopy',
  'prepareAccept',
  'commitAccept',
] as const;

export type RpcMethod = (typeof RPC_METHODS)[number];

type Async<F> = F extends (...args: infer A) => infer R ? (...args: A) => Promise<Awaited<R>> : never;

/** What the controller needs from a merge session, whether it lives in a worker or in-process. */
export type ServiceApi = { readonly [K in RpcMethod]: Async<MergeService[K]> } & {
  load(inputs: MergeInputs, options: MergeOptions, strings: Readonly<Record<string, string>>): Promise<Snapshot>;
  /** Asks a running operation to stop; it does not wait. */
  cancel(): void;
  dispose(): void;
};

export interface RpcRequest {
  readonly id: number;
  readonly method: string;
  readonly args: readonly unknown[];
}

export interface SerialisedError {
  readonly name: string;
  readonly message: string;
  readonly code: ErrorCode | undefined;
  readonly filesChanged: boolean;
  readonly nextStep: string;
  readonly retryable: boolean;
}

export type RpcResponse =
  | { readonly id: number; readonly ok: true; readonly value: unknown }
  | { readonly id: number; readonly ok: false; readonly error: SerialisedError };

export function serialiseError(error: unknown): SerialisedError {
  if (error instanceof ExcelMergeError) {
    return { name: error.name, message: error.message, code: error.code, filesChanged: error.filesChanged, nextStep: error.nextStep, retryable: error.retryable };
  }
  // The message of an unknown error can quote workbook content, so it never leaves the worker.
  return { name: error instanceof Error ? error.name : 'Error', message: '', code: undefined, filesChanged: false, nextStep: '', retryable: false };
}

export function deserialiseError(error: SerialisedError): Error {
  if (error.code === undefined) {
    const unknown = new Error('The merge worker failed unexpectedly.');
    unknown.name = error.name;
    return unknown;
  }
  return new ExcelMergeError(error.code, error.message, { filesChanged: error.filesChanged, nextStep: error.nextStep, retryable: error.retryable });
}

export function workerFailure(message: string, nextStep: string): ExcelMergeError {
  return new ExcelMergeError(ErrorCodes.workerFailed, message, { filesChanged: false, nextStep, retryable: true });
}

export class ServiceHost {
  private service: MergeService | undefined;

  async handle(request: RpcRequest): Promise<RpcResponse> {
    try {
      return { id: request.id, ok: true, value: await this.dispatch(request.method, request.args) };
    } catch (error: unknown) {
      return { id: request.id, ok: false, error: serialiseError(error) };
    }
  }

  private dispatch(method: string, args: readonly unknown[]): unknown {
    if (method === 'load') {
      const [inputs, options, strings] = args as [MergeInputs, MergeOptions, Record<string, string>];
      this.service = new MergeService(inputs, options, strings);
      return this.service.snapshot();
    }
    if (method === 'cancel') {
      this.service?.cancel();
      return undefined;
    }
    if (method === 'dispose') {
      this.service = undefined;
      return undefined;
    }
    if (!(RPC_METHODS as readonly string[]).includes(method)) {
      throw workerFailure('The merge worker received a request it does not know.', 'Reopen the merge window.');
    }
    const service = this.service;
    if (service === undefined) {
      throw workerFailure('The merge worker has no merge session loaded.', 'Reopen the merge window.');
    }
    const handler = (service as unknown as Record<string, (...a: unknown[]) => unknown>)[method] as (...a: unknown[]) => unknown;
    return Reflect.apply(handler, service, [...args]);
  }
}

export type Requester = (method: string, args: unknown[]) => Promise<unknown>;

/** Builds the client surface over any transport. */
export function createServiceProxy(request: Requester): ServiceApi {
  const api: Record<string, unknown> = {};
  for (const method of RPC_METHODS) {
    api[method] = (...args: unknown[]) => request(method, args);
  }
  api.load = (...args: unknown[]) => request('load', args);
  // Cancel and dispose are best effort: a failure here has nothing to undo, and the worker may already be gone.
  api.cancel = () => {
    request('cancel', []).catch(() => undefined);
  };
  api.dispose = () => {
    request('dispose', []).catch(() => undefined);
  };
  return api as unknown as ServiceApi;
}

/** Runs the service in the calling thread. Unit tests use it; the extension uses the worker. */
export function createLocalClient(): ServiceApi {
  const host = new ServiceHost();
  let next = 1;
  return createServiceProxy(async (method, args) => {
    const response = await host.handle({ id: next++, method, args });
    if (!response.ok) {
      throw deserialiseError(response.error);
    }
    return response.value;
  });
}