import * as os from 'node:os';
import * as path from 'node:path';
import { mkdtemp, readdir, readFile, rm, writeFile } from 'node:fs/promises';
import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import { nodeFs, saveWorkbook, sha256, type SaveFs, type SaveOptions } from '../../../src/ooxml';

let dir: string;
let target: string;
let backups: string;
const original = new TextEncoder().encode('original workbook');
const merged = new TextEncoder().encode('merged workbook');

beforeEach(async () => {
  dir = await mkdtemp(path.join(os.tmpdir(), 'excel-merge-save-'));
  target = path.join(dir, 'book.xlsx');
  backups = path.join(dir, 'storage', 'backups');
  await writeFile(target, original);
});
afterEach(async () => {
  await rm(dir, { recursive: true, force: true });
});

const options = (overrides: Partial<SaveOptions> = {}): SaveOptions => ({
  target,
  bytes: merged,
  backupDir: backups,
  expectedHash: sha256(original),
  validate: () => [],
  now: () => new Date('2026-12-16T10:00:00Z'),
  ...overrides,
});

const failing = (method: keyof SaveFs, code: string, when: (args: unknown[]) => boolean = () => true): SaveFs => ({
  ...nodeFs,
  [method]: async (...args: unknown[]) => {
    if (when(args)) {
      throw Object.assign(new Error(`${method} failed`), { code });
    }
    return (nodeFs[method] as (...a: unknown[]) => Promise<unknown>)(...args);
  },
});

async function expectUnchanged(): Promise<void> {
  await expect(readFile(target)).resolves.toEqual(Buffer.from(original));
  expect((await readdir(dir)).filter((f) => f.endsWith('.tmp'))).toEqual([]);
}

describe('saveWorkbook', () => {
  it('backs up the original, then replaces it with the validated merge', async () => {
    let validated: Uint8Array | undefined;
    const result = await saveWorkbook(options({ validate: (bytes) => ((validated = bytes), []) }));
    await expect(readFile(target)).resolves.toEqual(Buffer.from(merged));
    expect(result.backupPath).toBe(path.join(backups, '2026-12-16T10-00-00-000Z-book.xlsx'));
    await expect(readFile(result.backupPath as string)).resolves.toEqual(Buffer.from(original));
    expect(validated).toEqual(Buffer.from(merged));
    expect((await readdir(dir)).filter((f) => f.endsWith('.tmp'))).toEqual([]);
  });

  it('creates the file when it did not exist (no backup)', async () => {
    await rm(target);
    await expect(saveWorkbook(options({ expectedHash: undefined }))).resolves.toEqual({ backupPath: undefined });
    await expect(readFile(target)).resolves.toEqual(Buffer.from(merged));
  });

  it('refuses while Excel has the workbook open', async () => {
    await writeFile(path.join(dir, '~$book.xlsx'), 'lock');
    await expect(saveWorkbook(options())).rejects.toMatchObject({ code: 'EMR0400', filesChanged: false });
    await expectUnchanged();
  });

  it('refuses when the file changed on disk since it was read', async () => {
    await expect(saveWorkbook(options({ expectedHash: sha256(new Uint8Array([1])) }))).rejects.toMatchObject({ code: 'EMR0403' });
    await expectUnchanged();
  });

  it.each([
    ['writeFile', 'ENOSPC', 'EMR0402'],
    ['writeFile', 'EACCES', 'EMR0401'],
    ['writeFile', 'EROFS', 'EMR0401'],
    ['writeFile', 'EIO', 'EMR0404'],
    ['rename', 'EPERM', 'EMR0400'],
    ['rename', 'EBUSY', 'EMR0400'],
    ['rename', 'EXDEV', 'EMR0404'],
    ['copyFile', 'ENOSPC', 'EMR0402'],
    ['mkdir', 'EACCES', 'EMR0401'],
    ['readFile', 'EACCES', 'EMR0401'],
  ] as const)('%s failing with %s is reported as %s and changes nothing', async (method, errno, code) => {
    const fs = failing(method, errno, (args) => method !== 'readFile' || args[0] === target);
    await expect(saveWorkbook(options({ fs }))).rejects.toMatchObject({ code, filesChanged: false, retryable: true });
    await expectUnchanged();
  });

  it('fails when reading the temporary file back fails', async () => {
    const fs = failing('readFile', 'EIO', (args) => String(args[0]).endsWith('.tmp'));
    await expect(saveWorkbook(options({ fs }))).rejects.toMatchObject({ code: 'EMR0404' });
    await expectUnchanged();
  });

  it('fails when the bytes read back differ from those written', async () => {
    const fs: SaveFs = { ...nodeFs, readFile: async (file) => (file.endsWith('.tmp') ? new Uint8Array([9]) : nodeFs.readFile(file)) };
    await expect(saveWorkbook(options({ fs }))).rejects.toMatchObject({ code: 'EMR0301' });
    await expectUnchanged();
  });

  it('fails when the written file does not validate', async () => {
    await expect(saveWorkbook(options({ validate: () => ['bad cell'] }))).rejects.toMatchObject({ code: 'EMR0301', retryable: false });
    await expect(saveWorkbook(options({ validate: () => ['a', 'b'] }))).rejects.toThrow(/2 problems/);
    await expectUnchanged();
  });

  it('can be cancelled before the backup and before the rename', async () => {
    await expect(saveWorkbook(options({ isCancelled: () => true }))).rejects.toMatchObject({ code: 'EMR0405' });
    let calls = 0;
    await expect(saveWorkbook(options({ isCancelled: () => ++calls > 1 }))).rejects.toMatchObject({ code: 'EMR0405' });
    await expectUnchanged();
  });

  it('propagates unexpected errors when checking for the lock file', async () => {
    const fs = failing('access', 'EACCES');
    await expect(saveWorkbook(options({ fs }))).rejects.toThrow(/access failed/);
    await expectUnchanged();
  });

  it('ignores a temporary file that is already gone when cleaning up', async () => {
    const fs: SaveFs = { ...failing('rename', 'EXDEV'), unlink: () => Promise.reject(Object.assign(new Error('gone'), { code: 'ENOENT' })) };
    await expect(saveWorkbook(options({ fs }))).rejects.toMatchObject({ code: 'EMR0404' });
    await expect(readFile(target)).resolves.toEqual(Buffer.from(original));
  });
});
