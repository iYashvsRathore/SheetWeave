import { copyFile, mkdir, readdir, readFile, rename, rm, stat, writeFile } from 'node:fs/promises';
import * as path from 'node:path';
import { randomBytes } from 'node:crypto';
import { ErrorCodes, ExcelMergeError } from '../shared/errors';
import type { Translate } from '../shared/strings';

/**
 * Backups made before Accept Merge replaces a workbook live in extension storage, outside the
 * repository. Each has a small sidecar (`<backup>.json`) that records the file it belongs to, so it
 * can be restored. Nothing here reads workbook content.
 */

export interface BackupEntry {
  readonly backupPath: string;
  /** The workbook the backup was taken from. */
  readonly target: string;
  readonly created: Date;
  readonly size: number;
}

function failure(t: Translate, name: string, cause: unknown): ExcelMergeError {
  return new ExcelMergeError(ErrorCodes.backupFailed, t('host.error.backup', name), { filesChanged: false, nextStep: t('host.error.backup.next'), retryable: true, cause });
}

export async function recordBackup(backupPath: string, target: string): Promise<void> {
  await writeFile(`${backupPath}.json`, JSON.stringify({ version: 1, target }), 'utf8');
}

function isMissing(error: unknown): boolean {
  return error instanceof Error && 'code' in error && error.code === 'ENOENT';
}

/** Backups with a readable sidecar, newest first. A damaged sidecar is skipped (its backup file can still be copied by hand). */
export async function listBackups(dir: string, t: Translate): Promise<BackupEntry[]> {
  let names: string[];
  try {
    names = await readdir(dir);
  } catch (error: unknown) {
    if (isMissing(error)) {
      return [];
    }
    throw failure(t, path.basename(dir), error);
  }
  const entries: BackupEntry[] = [];
  for (const name of names.filter((n) => n.endsWith('.json'))) {
    const backupPath = path.join(dir, name.slice(0, -'.json'.length));
    try {
      const meta: unknown = JSON.parse(await readFile(path.join(dir, name), 'utf8'));
      const info = await stat(backupPath);
      if (typeof meta === 'object' && meta !== null && 'target' in meta && typeof meta.target === 'string') {
        entries.push({ backupPath, target: meta.target, created: info.mtime, size: info.size });
      }
    } catch (error: unknown) {
      if (!isMissing(error) && !(error instanceof SyntaxError)) {
        throw failure(t, name, error);
      }
    }
  }
  return entries.sort((a, b) => b.created.getTime() - a.created.getTime());
}

/** Copies a backup over the workbook it came from, through a temporary file, refusing while Excel has it open. */
export async function restoreBackup(entry: BackupEntry, t: Translate): Promise<void> {
  const name = path.basename(entry.target);
  const lock = path.join(path.dirname(entry.target), `~$${name}`);
  try {
    await stat(lock);
    throw new ExcelMergeError(ErrorCodes.fileLocked, t('host.error.restoreLocked', name), { filesChanged: false, nextStep: t('host.error.restoreLocked.next') });
  } catch (error: unknown) {
    if (error instanceof ExcelMergeError) {
      throw error;
    }
    if (!isMissing(error)) {
      throw failure(t, name, error);
    }
  }
  const temporary = path.join(path.dirname(entry.target), `.${name}.${randomBytes(6).toString('hex')}.excel-merge.tmp`);
  try {
    await mkdir(path.dirname(entry.target), { recursive: true });
    await copyFile(entry.backupPath, temporary);
    await rename(temporary, entry.target);
  } catch (error: unknown) {
    await rm(temporary, { force: true });
    throw failure(t, name, error);
  }
}

/** Deletes every file in a folder (backups with their sidecars, or drafts). Returns how many files and bytes it removed. */
export async function purgeFolder(dir: string, t: Translate): Promise<{ files: number; bytes: number }> {
  let names: string[];
  try {
    names = await readdir(dir);
  } catch (error: unknown) {
    if (isMissing(error)) {
      return { files: 0, bytes: 0 };
    }
    throw failure(t, path.basename(dir), error);
  }
  let bytes = 0;
  for (const name of names) {
    try {
      bytes += (await stat(path.join(dir, name))).size;
      await rm(path.join(dir, name), { force: true });
    } catch (error: unknown) {
      throw failure(t, name, error);
    }
  }
  return { files: names.length, bytes };
}

/** Number of files and bytes in a folder, for the confirmation before purging it. */
export async function folderSize(dir: string, t: Translate): Promise<{ files: number; bytes: number }> {
  let names: string[];
  try {
    names = await readdir(dir);
  } catch (error: unknown) {
    if (isMissing(error)) {
      return { files: 0, bytes: 0 };
    }
    throw failure(t, path.basename(dir), error);
  }
  let bytes = 0;
  for (const name of names) {
    bytes += (await stat(path.join(dir, name))).size;
  }
  return { files: names.length, bytes };
}
