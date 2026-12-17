import { chmod, mkdir, mkdtemp, readdir, rm, stat, writeFile } from 'node:fs/promises';
import * as path from 'node:path';
import { ErrorCodes, ExcelMergeError } from '../shared/errors';
import type { Translate } from '../shared/strings';

/**
 * Read-only temporary copies for Open in Excel. They live in extension storage, never in the
 * repository, and are deleted when the merge window's session ends. A copy is never the working
 * file, so an Excel lock on it cannot block Accept Merge.
 */
export class TemporaryCopies {
  private folder: Promise<string> | undefined;

  constructor(
    private readonly root: string,
    private readonly t: Translate,
  ) {}

  private session(): Promise<string> {
    this.folder ??= mkdir(this.root, { recursive: true }).then(() => mkdtemp(path.join(this.root, 'session-')));
    return this.folder;
  }

  async write(fileName: string, bytes: Uint8Array): Promise<string> {
    try {
      const folder = await this.session();
      const file = path.join(folder, path.basename(fileName));
      await rm(file, { force: true });
      await writeFile(file, bytes);
      await chmod(file, 0o444);
      return file;
    } catch (error: unknown) {
      throw new ExcelMergeError(ErrorCodes.openCopyFailed, this.t('host.error.openCopy', path.basename(fileName)), { filesChanged: false, nextStep: this.t('host.error.openCopy.next'), retryable: true, cause: error });
    }
  }

  /** Deletes this session's copies. Safe to call twice. */
  async dispose(): Promise<void> {
    const folder = this.folder;
    this.folder = undefined;
    if (folder !== undefined) {
      await rm(await folder, { recursive: true, force: true });
    }
  }

  /** Removes copies left by sessions that ended without cleaning up (for example after a crash). Recent folders may belong to another window and are kept. */
  static async purgeStale(root: string, maxAgeMs: number, now: number = Date.now()): Promise<number> {
    let names: string[];
    try {
      names = await readdir(root);
    } catch (error: unknown) {
      if (error instanceof Error && 'code' in error && error.code === 'ENOENT') {
        return 0;
      }
      throw error;
    }
    let removed = 0;
    for (const name of names) {
      const folder = path.join(root, name);
      if (now - (await stat(folder)).mtimeMs > maxAgeMs) {
        await rm(folder, { recursive: true, force: true });
        removed++;
      }
    }
    return removed;
  }
}
