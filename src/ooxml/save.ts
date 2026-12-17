import { createHash, randomBytes } from 'node:crypto';
import * as fsp from 'node:fs/promises';
import * as path from 'node:path';
import { ErrorCodes, ExcelMergeError, type ErrorCode } from '../shared/errors';

/**
 * Saves a merged workbook without ever leaving the original half-written:
 *
 * 1. refuse when Excel's lock file (`~$name.xlsx`) exists;
 * 2. refuse when the file changed on disk since the session read it;
 * 3. copy the original to the backup folder (extension storage, outside the repository);
 * 4. write a temporary file next to the original, read it back and validate it;
 * 5. rename the temporary file over the original.
 *
 * Any failure removes the temporary file and leaves the original untouched.
 */

export interface SaveFs {
  readFile(file: string): Promise<Uint8Array>;
  writeFile(file: string, data: Uint8Array, options: { flag: 'wx' }): Promise<void>;
  copyFile(from: string, to: string): Promise<void>;
  mkdir(dir: string, options: { recursive: true }): Promise<unknown>;
  rename(from: string, to: string): Promise<void>;
  unlink(file: string): Promise<void>;
  access(file: string): Promise<void>;
}

export const nodeFs: SaveFs = {
  readFile: (file) => fsp.readFile(file),
  writeFile: (file, data, options) => fsp.writeFile(file, data, options),
  copyFile: (from, to) => fsp.copyFile(from, to),
  mkdir: (dir, options) => fsp.mkdir(dir, options),
  rename: (from, to) => fsp.rename(from, to),
  unlink: (file) => fsp.unlink(file),
  access: (file) => fsp.access(file),
};

export interface SaveOptions {
  readonly target: string;
  readonly bytes: Uint8Array;
  /** Folder for backups, in extension storage. */
  readonly backupDir: string;
  /** SHA-256 of the file when the session read it, or `undefined` when it did not exist. */
  readonly expectedHash: string | undefined;
  /** Problems found in the bytes read back from the temporary file; empty means valid. */
  validate(bytes: Uint8Array): readonly string[];
  isCancelled?(): boolean;
  readonly fs?: SaveFs;
  readonly now?: () => Date;
}

export interface SaveResult {
  /** Where the original was copied, or `undefined` when there was no original. */
  readonly backupPath: string | undefined;
}

export function sha256(data: Uint8Array): string {
  return createHash('sha256').update(data).digest('hex');
}

function errorCode(error: unknown): string | undefined {
  return error instanceof Error && 'code' in error && typeof error.code === 'string' ? error.code : undefined;
}

function fail(code: ErrorCode, message: string, nextStep: string, cause?: unknown): never {
  throw new ExcelMergeError(code, message, { filesChanged: false, nextStep, retryable: code !== ErrorCodes.validationFailed, cause });
}

function fileSystemError(error: unknown, step: 'backup' | 'write' | 'replace', file: string): never {
  const code = errorCode(error);
  const name = path.basename(file);
  if (code === 'ENOSPC') {
    fail(ErrorCodes.diskFull, `There is not enough disk space to save ${name}. The workbook was not changed.`, 'Free some disk space and try again.', error);
  }
  if ((code === 'EPERM' || code === 'EBUSY') && step === 'replace') {
    fail(ErrorCodes.fileLocked, `${name} is in use by another program, so it could not be replaced. The workbook was not changed.`, 'Close the workbook in Excel or any other program, then try again.', error);
  }
  if (code === 'EACCES' || code === 'EPERM' || code === 'EROFS') {
    fail(ErrorCodes.fileReadOnly, `${name} or its folder is read-only, or access was denied. The workbook was not changed.`, 'Check the file permissions and the read-only attribute, then try again.', error);
  }
  fail(ErrorCodes.saveFailed, `Saving ${name} failed during the ${step} step. The workbook was not changed.`, 'Try again. If it keeps failing, check the log for details.', error);
}

async function exists(fs: SaveFs, file: string): Promise<boolean> {
  try {
    await fs.access(file);
    return true;
  } catch (error: unknown) {
    if (errorCode(error) === 'ENOENT') {
      return false;
    }
    throw error;
  }
}

function timestamp(date: Date): string {
  return date.toISOString().replace(/[:.]/g, '-');
}

export async function saveWorkbook(options: SaveOptions): Promise<SaveResult> {
  const fs = options.fs ?? nodeFs;
  const target = options.target;
  const dir = path.dirname(target);
  const name = path.basename(target);
  const checkCancelled = (): void => {
    if (options.isCancelled?.() === true) {
      fail(ErrorCodes.cancelled, `Saving ${name} was cancelled. The workbook was not changed.`, 'Choose Accept Merge again when you are ready.');
    }
  };

  if (await exists(fs, path.join(dir, `~$${name}`))) {
    fail(ErrorCodes.fileLocked, `${name} is open in Excel (its lock file ~$${name} exists). The workbook was not changed.`, 'Close the workbook in Excel, then try again.');
  }

  let original: Uint8Array | undefined;
  try {
    original = await fs.readFile(target);
  } catch (error: unknown) {
    if (errorCode(error) !== 'ENOENT') {
      fileSystemError(error, 'backup', target);
    }
  }
  const actualHash = original === undefined ? undefined : sha256(original);
  if (actualHash !== options.expectedHash) {
    fail(ErrorCodes.fileChanged, `${name} changed on disk after the merge window read it. The workbook was not changed.`, 'Refresh the merge window to read the new version, then resolve again.');
  }
  checkCancelled();

  let backupPath: string | undefined;
  if (original !== undefined) {
    backupPath = path.join(options.backupDir, `${timestamp((options.now ?? (() => new Date()))())}-${name}`);
    try {
      await fs.mkdir(options.backupDir, { recursive: true });
      await fs.copyFile(target, backupPath);
    } catch (error: unknown) {
      fileSystemError(error, 'backup', backupPath);
    }
  }

  const temporary = path.join(dir, `.${name}.${randomBytes(6).toString('hex')}.excel-merge.tmp`);
  const cleanup = async (): Promise<void> => {
    try {
      await fs.unlink(temporary);
    } catch {
      // Already gone or never created; nothing else to clean up.
    }
  };
  try {
    try {
      await fs.writeFile(temporary, options.bytes, { flag: 'wx' });
    } catch (error: unknown) {
      fileSystemError(error, 'write', target);
    }
    let written: Uint8Array;
    try {
      written = await fs.readFile(temporary);
    } catch (error: unknown) {
      fileSystemError(error, 'write', target);
    }
    if (sha256(written) !== sha256(options.bytes)) {
      fail(ErrorCodes.validationFailed, `The saved copy of ${name} did not match what was written. The workbook was not changed.`, 'Check the disk for errors, then try again.');
    }
    const problems = options.validate(written);
    if (problems.length > 0) {
      fail(ErrorCodes.validationFailed, `The merged ${name} failed validation (${problems.length} problem${problems.length === 1 ? '' : 's'}). The workbook was not changed.`, 'Show the log for the problems found, and resolve the conflict in Excel.');
    }
    checkCancelled();
    try {
      await fs.rename(temporary, target);
    } catch (error: unknown) {
      fileSystemError(error, 'replace', target);
    }
  } catch (error: unknown) {
    await cleanup();
    throw error;
  }
  return { backupPath };
}
