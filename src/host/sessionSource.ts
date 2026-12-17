import { readFile } from 'node:fs/promises';
import * as path from 'node:path';
import { readConflict, readStages, removeFile, stageFile, verifyUnchanged, type ConflictedFile, type GitRunner } from '../git';
import { sha256 } from '../ooxml';
import { ErrorCodes, ExcelMergeError } from '../shared/errors';
import type { Translate } from '../shared/strings';
import type { MergeInputs } from './mergeService';
import { readInputs, type SessionDescriptor } from './sessionFile';

/**
 * Where a merge window gets its three workbook versions and what happens to the result. A git
 * conflict and a session file (the development entry) are both sources, so the window, the
 * controller and the editor treat them the same way.
 */
export interface SessionSource {
  /** The file name shown in the title bar and in messages. */
  readonly name: string;
  /** The file Accept Merge writes. */
  readonly output: string;
  read(): Promise<MergeInputs>;
  /** Called just before the file is written. Throws when the source changed under the window. */
  verify?(): Promise<void>;
  /** Called after the file was written (`write`) or backed up for deletion (`delete`). */
  finish?(target: string, action: 'write' | 'delete'): Promise<void>;
}

export function descriptorSource(descriptor: SessionDescriptor, t: Translate): SessionSource {
  return {
    name: descriptor.name,
    output: descriptor.output,
    read: () => readInputs(descriptor, t),
  };
}

async function workingHash(file: string, t: Translate): Promise<string | undefined> {
  try {
    return sha256(await readFile(file));
  } catch (error: unknown) {
    if (error instanceof Error && 'code' in error && error.code === 'ENOENT') {
      return undefined;
    }
    throw new ExcelMergeError(ErrorCodes.inputUnreadable, t('host.error.input', path.basename(file)), { filesChanged: false, nextStep: t('host.error.input.next'), retryable: true, cause: error });
  }
}

/** A workbook with a merge conflict in the git index: stages 1, 2 and 3. Accept Merge stages the result. */
export class GitSource implements SessionSource {
  readonly name: string;
  readonly output: string;

  private constructor(
    private readonly runner: GitRunner,
    private conflict: ConflictedFile,
    private readonly t: Translate,
  ) {
    this.name = path.basename(conflict.absolute);
    this.output = conflict.absolute;
  }

  /** Reads the conflict state of `file` from git. Throws a typed error when it is not a conflicted file in a repository. */
  static async open(runner: GitRunner, file: string, t: Translate): Promise<GitSource> {
    return new GitSource(runner, await readConflict(runner, file), t);
  }

  get info(): ConflictedFile {
    return this.conflict;
  }

  async read(): Promise<MergeInputs> {
    // Read again each time (Refresh), so a changed index is picked up with its new stage ids.
    this.conflict = await readConflict(this.runner, this.conflict.absolute);
    const stages = await readStages(this.runner, this.conflict);
    const targetHash = await workingHash(this.conflict.absolute, this.t);
    return { fileName: this.name, incomingRef: this.conflict.operation.incomingRef, currentRef: this.conflict.operation.currentRef, ...stages, targetHash };
  }

  verify(): Promise<void> {
    return verifyUnchanged(this.runner, this.conflict);
  }

  async finish(_target: string, action: 'write' | 'delete'): Promise<void> {
    await (action === 'delete' ? removeFile(this.runner, this.conflict) : stageFile(this.runner, this.conflict));
  }
}
