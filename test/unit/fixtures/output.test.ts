import * as os from 'node:os';
import * as path from 'node:path';
import { mkdir, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import { GENERATED_MARKER, prepareGeneratedDirectory, writeFixtures, type FixtureManifest } from '../../../test/fixtures/generator/index';
import { packageProblems } from './readback';

let root: string;
beforeEach(async () => {
  root = await mkdtemp(path.join(os.tmpdir(), 'excel-merge-fixtures-'));
});
afterEach(async () => {
  await rm(root, { recursive: true, force: true });
});

describe('writeFixtures', () => {
  it('writes scenarios, invalid inputs and a manifest', async () => {
    const out = path.join(root, 'generated');
    const manifest = await writeFixtures(out, { skipLarge: true });
    const onDisk = JSON.parse(await readFile(path.join(out, 'manifest.json'), 'utf8')) as FixtureManifest;
    expect(onDisk).toEqual(manifest);
    expect(manifest.scenarios.map((s) => s.id)).not.toContain('large-50k');
    expect(manifest.invalid.map((i) => i.file)).not.toContain('invalid/zip-bomb.xlsx');
    const acceptance = manifest.scenarios.find((s) => s.id === 'acceptance-append');
    expect(acceptance?.files).toEqual({
      base: 'scenarios/acceptance-append/base.xlsx',
      current: 'scenarios/acceptance-append/current.xlsx',
      incoming: 'scenarios/acceptance-append/incoming.xlsx',
    });
    expect(acceptance?.expect.current?.sheets).toEqual([{ name: 'Orders', sheetId: 1, lastRow: 121 }]);
    expect(manifest.scenarios.find((s) => s.id === 'rich-features')?.expect.base).toMatchObject({ macroEnabled: true, charts: 1, pivotTables: 1, tables: 1 });
    for (const scenario of manifest.scenarios) {
      for (const file of Object.values(scenario.files)) {
        expect(packageProblems(await readFile(path.join(out, file)))).toEqual([]);
      }
    }
    // Regenerating over its own output is allowed.
    await expect(writeFixtures(out, { skipLarge: true })).resolves.toBeDefined();
  });
});

describe('prepareGeneratedDirectory', () => {
  it('creates a missing directory with a marker', async () => {
    const dir = path.join(root, 'new');
    await prepareGeneratedDirectory(dir);
    await expect(readFile(path.join(dir, GENERATED_MARKER), 'utf8')).resolves.toContain('Safe to delete');
  });

  it('refuses to delete a non-empty directory it did not create', async () => {
    const dir = path.join(root, 'user-data');
    await mkdir(dir);
    await writeFile(path.join(dir, 'important.xlsx'), 'keep me');
    await expect(prepareGeneratedDirectory(dir)).rejects.toThrow(/not created by this script/);
    await expect(readFile(path.join(dir, 'important.xlsx'), 'utf8')).resolves.toBe('keep me');
  });

  it('refuses a path that is a file', async () => {
    const file = path.join(root, 'file.txt');
    await writeFile(file, 'x');
    await expect(prepareGeneratedDirectory(file)).rejects.toThrow(/not a directory/);
  });

  it('accepts an existing empty directory', async () => {
    const dir = path.join(root, 'empty');
    await mkdir(dir);
    await prepareGeneratedDirectory(dir);
    await expect(readFile(path.join(dir, GENERATED_MARKER), 'utf8')).resolves.toBeTruthy();
  });
});
