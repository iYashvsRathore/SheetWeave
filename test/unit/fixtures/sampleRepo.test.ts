import * as os from 'node:os';
import * as path from 'node:path';
import { mkdir, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { expectedStages, SCENARIOS } from '../../../test/fixtures/generator/index';
import { createSampleRepo, parseUnmerged, runGit, SAMPLE_REPO_MODES, type SampleRepoResult } from '../../../test/fixtures/generator/sampleRepo';

let root: string;
const results = new Map<string, SampleRepoResult>();

beforeAll(async () => {
  root = await mkdtemp(path.join(os.tmpdir(), 'excel-merge-repo-'));
  for (const mode of SAMPLE_REPO_MODES) {
    results.set(mode, await createSampleRepo({ outDir: path.join(root, mode), mode }));
  }
}, 240_000);

afterAll(async () => {
  await rm(root, { recursive: true, force: true });
});

const repoScenarios = SCENARIOS.filter((s) => s.inSampleRepo);

describe.each(SAMPLE_REPO_MODES)('sample repository (%s)', (mode) => {
  it('leaves every scenario conflicted with the expected index stages', () => {
    const result = results.get(mode);
    const expected = repoScenarios
      .filter((s) => mode !== 'stash-pop' || expectedStages(s.build()).length === 3)
      .map((s) => ({ path: s.fileName, stages: expectedStages(s.build()) }))
      .sort((a, b) => a.path.localeCompare(b.path));
    expect(result?.conflicts).toEqual(expected);
  });

  it('stores the scenario versions in the index stages', async () => {
    const result = results.get(mode);
    if (result === undefined) {
      throw new Error('missing result');
    }
    const stage2 = await runGit('git', result.dir, ['cat-file', 'blob', ':2:orders-append.xlsx'], process.env);
    const stage3 = await runGit('git', result.dir, ['cat-file', 'blob', ':3:orders-append.xlsx'], process.env);
    expect(stage2.code).toBe(0);
    expect(stage3.code).toBe(0);
    expect(stage2.stdout).not.toEqual(stage3.stdout);
  });
});

describe('sample repository labels and safety', () => {
  it('reports what git calls ours and theirs', () => {
    expect(results.get('merge')).toMatchObject({ oursLabel: 'main', theirsLabel: 'feature/q4' });
    expect(results.get('rebase')).toMatchObject({ oursLabel: 'main', theirsLabel: 'feature/q4' });
    expect(results.get('stash-pop')).toMatchObject({ theirsLabel: 'stash@{0}' });
  });

  it('records the operation in progress', async () => {
    const dir = (mode: string): string => results.get(mode)?.dir ?? '';
    await expect(readFile(path.join(dir('merge'), '.git', 'MERGE_HEAD'), 'utf8')).resolves.toMatch(/^[0-9a-f]{40}/);
    await expect(readFile(path.join(dir('cherry-pick'), '.git', 'CHERRY_PICK_HEAD'), 'utf8')).resolves.toMatch(/^[0-9a-f]{40}/);
    const rebaseState = await runGit('git', dir('rebase'), ['rev-parse', '--git-path', 'rebase-merge'], process.env);
    await expect(readFile(path.join(dir('rebase'), rebaseState.stdout.trim(), 'head-name'), 'utf8')).resolves.toContain('refs/heads/feature/q4');
  });

  it('refuses to overwrite a directory it did not create', async () => {
    const dir = path.join(root, 'user-repo');
    await mkdir(dir);
    await writeFile(path.join(dir, 'keep.txt'), 'keep');
    await expect(createSampleRepo({ outDir: dir, mode: 'merge' })).rejects.toThrow(/not created by this script/);
    await expect(readFile(path.join(dir, 'keep.txt'), 'utf8')).resolves.toBe('keep');
  });

  it('explains when git is missing', async () => {
    await expect(createSampleRepo({ outDir: path.join(root, 'no-git'), mode: 'merge', gitPath: 'git-does-not-exist-excel-merge' })).rejects.toThrow(/git was not found/);
  });
});

describe('parseUnmerged', () => {
  it('groups stages by path, including paths with spaces', () => {
    const sha = 'a'.repeat(40);
    const output = [`100644 ${sha} 1\tdir/my book.xlsx`, `100644 ${sha} 3\tdir/my book.xlsx`, `100644 ${sha} 2\ta.xlsx`, ''].join('\u0000');
    expect(parseUnmerged(output)).toEqual([
      { path: 'a.xlsx', stages: [2] },
      { path: 'dir/my book.xlsx', stages: [1, 3] },
    ]);
  });

  it('rejects malformed records', () => {
    expect(() => parseUnmerged('garbage\u0000')).toThrow(/Unexpected ls-files record/);
  });
});
