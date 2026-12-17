import { readFile } from 'node:fs/promises';
import * as path from 'node:path';
import { ErrorCodes, ExcelMergeError } from '../shared/errors';
import type { Translate } from '../shared/strings';
import { sha256 } from '../ooxml';
import type { MergeInputs } from './mergeService';

/**
 * A merge session file (`*.sheetweave.json`) names the three workbook versions on disk, the labels
 * for the panes, and where Accept Merge writes the result. Phase 5 builds sessions from git stages;
 * until then this is how the merge window is opened against the generated fixtures.
 */

export const SESSION_FILE_SUFFIX = '.sheetweave.json';

export interface SessionDescriptor {
  readonly name: string;
  readonly incomingRef: string;
  readonly currentRef: string;
  readonly base: string | undefined;
  readonly current: string | undefined;
  readonly incoming: string | undefined;
  readonly output: string;
}

function invalid(file: string, reason: string, t: Translate): never {
  throw new ExcelMergeError(ErrorCodes.invalidSession, t('host.error.session', path.basename(file), reason), { filesChanged: false, nextStep: t('host.error.session.next') });
}

/** Parses a session file. Relative paths resolve against the folder of the session file. */
export function parseDescriptor(text: string, file: string, t: Translate): SessionDescriptor {
  let raw: unknown;
  try {
    raw = JSON.parse(text);
  } catch {
    return invalid(file, 'it is not valid JSON', t);
  }
  if (typeof raw !== 'object' || raw === null) {
    return invalid(file, 'it is not an object', t);
  }
  const record = raw as Record<string, unknown>;
  if (record.version !== 1) {
    return invalid(file, 'its version is not 1', t);
  }
  const text_ = (key: string, required: boolean): string | undefined => {
    const value = record[key];
    if (value === undefined && !required) {
      return undefined;
    }
    if (typeof value !== 'string' || value === '') {
      return invalid(file, `"${key}" must be a non-empty string`, t);
    }
    return value;
  };
  const dir = path.dirname(file);
  const resolveFile = (value: string | undefined): string | undefined => (value === undefined ? undefined : path.resolve(dir, value));
  const current = resolveFile(text_('current', false));
  const incoming = resolveFile(text_('incoming', false));
  if (current === undefined && incoming === undefined) {
    return invalid(file, 'it names neither a current nor an incoming workbook', t);
  }
  return {
    name: path.basename(text_('name', true) as string),
    incomingRef: text_('incomingRef', true) as string,
    currentRef: text_('currentRef', true) as string,
    base: resolveFile(text_('base', false)),
    current,
    incoming,
    output: path.resolve(dir, text_('output', true) as string),
  };
}

export interface FileReader {
  read(file: string): Promise<Uint8Array>;
}

export const nodeReader: FileReader = { read: (file) => readFile(file) };

async function readInput(reader: FileReader, file: string | undefined, t: Translate): Promise<Uint8Array | undefined> {
  if (file === undefined) {
    return undefined;
  }
  try {
    return await reader.read(file);
  } catch (error: unknown) {
    throw new ExcelMergeError(ErrorCodes.inputUnreadable, t('host.error.input', path.basename(file)), { filesChanged: false, nextStep: t('host.error.input.next'), retryable: true, cause: error });
  }
}

export async function readInputs(descriptor: SessionDescriptor, t: Translate, reader: FileReader = nodeReader): Promise<MergeInputs> {
  const [base, current, incoming] = await Promise.all([readInput(reader, descriptor.base, t), readInput(reader, descriptor.current, t), readInput(reader, descriptor.incoming, t)]);
  let targetHash: string | undefined;
  try {
    targetHash = sha256(await reader.read(descriptor.output));
  } catch (error: unknown) {
    if (!(error instanceof Error && 'code' in error && error.code === 'ENOENT')) {
      throw new ExcelMergeError(ErrorCodes.inputUnreadable, t('host.error.input', path.basename(descriptor.output)), { filesChanged: false, nextStep: t('host.error.input.next'), retryable: true, cause: error });
    }
  }
  return { fileName: path.basename(descriptor.output), incomingRef: descriptor.incomingRef, currentRef: descriptor.currentRef, base, current, incoming, targetHash };
}
