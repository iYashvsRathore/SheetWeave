import { mkdir, mkdtemp, readFile, readdir, rm, stat, utimes, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import * as path from 'node:path';
import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import { folderSize, listBackups, purgeFolder, recordBackup, restoreBackup } from '../../../src/host/backups';
import { descriptorSource, GitSource } from '../../../src/host/sessionSource';
import { ErrorCodes } from '../../../src/shared/errors';
import { makeTranslate } from '../../../src/shared/strings';
import { createGitRunner } from '../../../src/git';

const t = makeTranslate({});
let dir: string;
beforeEach(async () => {
  dir = await mkdtemp(path.join(tmpdir(), 'emr-backups-'));
});
afterEach(async () => {
  await rm(dir, { recursive: true, force: true });
});

async function backup(name: string, target: string, content: string, age = 0): Promise<string> {
  const folder = path.join(dir, 'backups');
  await mkdir(folder, { recursive: true });
  const file = path.join(folder, name);
  await writeFile(file, content);
  await recordBackup(file, target);
  const when = new Date(Date.now() - age);
  await utimes(file, when, when);
  return file;
}

describe('backups', () => {
  it('lists backups with the file each belongs to, newest first, and skips a damaged sidecar or an orphan', async () => {
    const target = path.join(dir, 'sales.xlsx');
    await backup('old-sales.xlsx', target, 'old', 5000);
    await backup('new-sales.xlsx', target, 'new', 1000);
    await writeFile(path.join(dir, 'backups', 'broken.xlsx.json'), '{nope');
    await writeFile(path.join(dir, 'backups', 'orphan.xlsx.json'), JSON.stringify({ version: 1, target }));
    await writeFile(path.join(dir, 'backups', 'shapeless.xlsx'), 'x');
    await writeFile(path.join(dir, 'backups', 'shapeless.xlsx.json'), '{"version":1}');
    const entries = await listBackups(path.join(dir, 'backups'), t);
    expect(entries.map((e) => path.basename(e.backupPath))).toEqual(['new-sales.xlsx', 'old-sales.xlsx']);
    expect(entries[0]).toMatchObject({ target, size: 3 });
  });

  it('lists nothing when there is no backup folder, and reports a folder it cannot read', async () => {
    expect(await listBackups(path.join(dir, 'none'), t)).toEqual([]);
    const notAFolder = path.join(dir, 'file');
    await writeFile(notAFolder, 'x');
    await expect(listBackups(notAFolder, t)).rejects.toMatchObject({ code: ErrorCodes.backupFailed, filesChanged: false });
  });

  it('restores a backup over the workbook through a temporary file, leaving no temporary file behind', async () => {
    const target = path.join(dir, 'sales.xlsx');
    await writeFile(target, 'merged result');
    const file = await backup('b-sales.xlsx', target, 'before the merge');
    const [entry] = await listBackups(path.join(dir, 'backups'), t);
    await restoreBackup(entry as NonNullable<typeof entry>, t);
    expect(await readFile(target, 'utf8')).toBe('before the merge');
    expect(await readFile(file, 'utf8')).toBe('before the merge');
    expect((await readdir(dir)).filter((n) => n.endsWith('.tmp'))).toEqual([]);
  });

  it('refuses while Excel has the workbook open, and changes nothing', async () => {
    const target = path.join(dir, 'sales.xlsx');
    await writeFile(target, 'current');
    await writeFile(path.join(dir, '~$sales.xlsx'), 'lock');
    await backup('b-sales.xlsx', target, 'old');
    const [entry] = await listBackups(path.join(dir, 'backups'), t);
    await expect(restoreBackup(entry as NonNullable<typeof entry>, t)).rejects.toMatchObject({ code: ErrorCodes.fileLocked, filesChanged: false });
    expect(await readFile(target, 'utf8')).toBe('current');
  });

  it('reports a restore that fails, removes its temporary file, and leaves the workbook alone', async () => {
    const target = path.join(dir, 'sales.xlsx');
    await writeFile(target, 'current');
    const entry = { backupPath: path.join(dir, 'missing-backup'), target, created: new Date(), size: 0 };
    await expect(restoreBackup(entry, t)).rejects.toMatchObject({ code: ErrorCodes.backupFailed });
    expect(await readFile(target, 'utf8')).toBe('current');
    expect((await readdir(dir)).filter((n) => n.endsWith('.tmp'))).toEqual([]);
  });

  it('measures and purges a folder, and handles one that does not exist', async () => {
    await backup('a.xlsx', 'x', '12345');
    const folder = path.join(dir, 'backups');
    const before = await folderSize(folder, t);
    expect(before.files).toBe(2);
    expect(before.bytes).toBeGreaterThan(5);
    expect(await purgeFolder(folder, t)).toEqual(before);
    expect(await readdir(folder)).toEqual([]);
    expect(await purgeFolder(path.join(dir, 'none'), t)).toEqual({ files: 0, bytes: 0 });
    expect(await folderSize(path.join(dir, 'none'), t)).toEqual({ files: 0, bytes: 0 });
    const notAFolder = path.join(dir, 'file');
    await writeFile(notAFolder, 'x');
    await expect(purgeFolder(notAFolder, t)).rejects.toMatchObject({ code: ErrorCodes.backupFailed });
    await expect(folderSize(notAFolder, t)).rejects.toMatchObject({ code: ErrorCodes.backupFailed });
    await expect(stat(folder)).resolves.toBeDefined();
  });
});

describe('session sources', () => {
  it('a session file source reads its inputs and has nothing to verify or finish', async () => {
    const files = ['c.xlsx', 'i.xlsx'].map((n) => path.join(dir, n));
    for (const f of files) {
      await writeFile(f, 'x');
    }
    const source = descriptorSource({ name: 'sales.xlsx', incomingRef: 'I', currentRef: 'C', base: undefined, current: files[0], incoming: files[1], output: path.join(dir, 'out.xlsx') }, t);
    expect(source.name).toBe('sales.xlsx');
    expect('verify' in source).toBe(false);
    expect((await source.read()).incomingRef).toBe('I');
  });

  it('a git source refuses a file that is not conflicted before any window opens', async () => {
    await writeFile(path.join(dir, 'a.xlsx'), 'x');
    await expect(GitSource.open(createGitRunner(), path.join(dir, 'a.xlsx'), t)).rejects.toMatchObject({ code: ErrorCodes.notRepository });
  });
});
