import { strFromU8, strToU8, unzipSync, zipSync, type Zippable } from 'fflate';
import { applyToScope, createSession, diffWorkbook, resolve, type Action, type Conflict, type DiffOptions, type MergeSession } from '../../../src/engine';
import { readWorkbook, writeMergedWorkbook, type MergeSources, type SourceWorkbook, type WriteResult } from '../../../src/ooxml';
import { buildWorkbook, type WorkbookSpec } from '../../fixtures/generator/workbook';

/** Builds, patches and merges workbooks for writer tests. */

export const MAIN_NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';

/** Replaces or adds parts (string or bytes), or removes them (`null`). */
export function patchZip(zip: Uint8Array, changes: Record<string, string | Uint8Array | null | ((old: string) => string)>): Uint8Array {
  const entries = unzipSync(zip);
  const out: Zippable = {};
  for (const [name, data] of Object.entries(entries)) {
    const change = changes[name];
    if (change === null) {
      continue;
    }
    const bytes = change === undefined ? data : typeof change === 'function' ? strToU8(change(strFromU8(data))) : typeof change === 'string' ? strToU8(change) : change;
    out[name] = [bytes, { level: 6 }];
  }
  for (const [name, change] of Object.entries(changes)) {
    if (!(name in entries) && change !== null && typeof change !== 'function') {
      out[name] = [typeof change === 'string' ? strToU8(change) : change, { level: 6 }];
    }
  }
  return zipSync(out);
}

export interface Merge {
  readonly sources: MergeSources;
  readonly session: MergeSession;
  write(session?: MergeSession): WriteResult;
  /** Resolves every conflict with `action`, or per conflict with `choose`. */
  resolveAll(action: Action | ((conflict: Conflict, index: number) => Action)): MergeSession;
}

export function merge(base: Uint8Array | WorkbookSpec | undefined, current: Uint8Array | WorkbookSpec, incoming: Uint8Array | WorkbookSpec | undefined, options: DiffOptions = {}): Merge {
  const read = (input: Uint8Array | WorkbookSpec | undefined): SourceWorkbook | undefined => (input === undefined ? undefined : readWorkbook(input instanceof Uint8Array ? input : buildWorkbook(input)));
  const sources = { base: read(base), current: read(current) as SourceWorkbook, incoming: read(incoming) };
  const diff = diffWorkbook(sources.base?.model, sources.current.model, sources.incoming?.model, options);
  const session = createSession(diff, { autoMergeOneSided: false });
  return {
    sources,
    session,
    write: (s = session) => writeMergedWorkbook(sources, s),
    resolveAll: (action) => {
      if (typeof action === 'string') {
        return applyToScope(session, 'workbook', action).session;
      }
      let s = session;
      diff.conflicts.forEach((conflict, i) => {
        s = resolve(s, [conflict.id], action(conflict, i)).session;
      });
      return s;
    },
  };
}

export function written(result: WriteResult): Uint8Array {
  if (!result.ok) {
    throw new Error(`Blocked: ${JSON.stringify(result.blockers)}`);
  }
  return result.bytes;
}

export function blockers(result: WriteResult): string[] {
  return result.ok ? [] : result.blockers.map((b) => (b.code === 'incoming-change' ? `incoming-change:${b.change ?? ''}` : b.code));
}

export function part(zip: Uint8Array, name: string): string {
  const data = unzipSync(zip)[name];
  if (data === undefined) {
    throw new Error(`Missing part ${name}`);
  }
  return strFromU8(data);
}
