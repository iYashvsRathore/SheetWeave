import { mkdtemp, realpath, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import * as path from 'node:path';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import {
  createGitRunner,
  detectOperation,
  findRepository,
  listConflictedWorkbooks,
  parseUnmerged,
  readConflict,
  readStage,
  readStageIds,
  readStages,
  removeFile,
  stageFile,
  verifyUnchanged,
  type GitResult,
  type GitRunner,
} from '../../../src/git';
import { ErrorCodes, ExcelMergeError } from '../../../src/shared/errors';
import { buildScenarioFiles, scenarioById } from '../../fixtures/generator/index';
import { createSampleRepo, type SampleRepoMode, type SampleRepoResult } from '../../fixtures/generator/sampleRepo';

const root = { current: '' };
beforeAll(async () => {
  root.current = await mkdtemp(path.join(tmpdir(), 'emr-git-'));
});
afterAll(async () => {
  await rm(root.current, { recursive: true, force: true });
});

let counter = 0;
async function repo(mode: SampleRepoMode, ids: readonly string[]): Promise<SampleRepoResult> {
  return createSampleRepo({ outDir: path.join(root.current, `repo-${counter++}`), mode, scenarios: ids.map((id) => scenarioById(id)) });
}

const runner = createGitRunner();
const file = (result: SampleRepoResult, id: string): string => path.join(result.dir, scenarioById(id).fileName);

function stub(handler: (args: readonly string[]) => Partial<GitResult>): GitRunner {
  return { run: (_cwd, args) => Promise.resolve({ code: 0, stdout: Buffer.alloc(0), stderr: '', ...handler(args) }) };
}

/** Runs git in `dir` with an identity, so commits work on a machine with no git configuration. */
function gitIn(dir: string): (...args: string[]) => Promise<GitResult> {
  return (...args) => runner.run(dir, ['-c', 'user.name=t', '-c', 'user.email=t@example.invalid', '-c', 'commit.gpgsign=false', ...args]);
}

describe('reading a merge conflict from git', () => {
  let merge: SampleRepoResult;
  beforeAll(async () => {
    merge = await repo('merge', ['three-sheets', 'modify-delete', 'add-add', 'multi-hunk']);
  });

  it('finds the repository root and the path relative to it', async () => {
    const found = await findRepository(runner, file(merge, 'three-sheets'));
    expect((await realpath(found.root)).toLowerCase()).toBe((await realpath(merge.dir)).toLowerCase());
    expect(found.relative).toBe('sales-report.xlsx');
  });

  it('reads the three stages as the exact bytes of the base, current and incoming workbooks', async () => {
    const conflict = await readConflict(runner, file(merge, 'three-sheets'));
    expect(conflict.ids.base).toMatch(/^[0-9a-f]{40,64}$/);
    const stages = await readStages(runner, conflict);
    const expected = buildScenarioFiles(scenarioById('three-sheets'));
    expect(Buffer.from(stages.base as Uint8Array).equals(Buffer.from(expected.base as Uint8Array))).toBe(true);
    expect(Buffer.from(stages.current as Uint8Array).equals(Buffer.from(expected.current as Uint8Array))).toBe(true);
    expect(Buffer.from(stages.incoming as Uint8Array).equals(Buffer.from(expected.incoming as Uint8Array))).toBe(true);
  });

  it('names the sides with the real branch names for a merge: current is HEAD, incoming is the merged branch', async () => {
    const conflict = await readConflict(runner, file(merge, 'three-sheets'));
    expect(conflict.operation).toEqual({ kind: 'merge', currentRef: 'main', incomingRef: 'feature/q4' });
  });

  it('handles add/add (no base) and modify/delete (one side missing)', async () => {
    const addAdd = await readConflict(runner, file(merge, 'add-add'));
    expect(addAdd.ids.base).toBeUndefined();
    expect(addAdd.ids.current).toBeDefined();
    expect(addAdd.ids.incoming).toBeDefined();
    const modifyDelete = await readConflict(runner, file(merge, 'modify-delete'));
    expect(modifyDelete.ids.base).toBeDefined();
    expect(modifyDelete.ids.current).toBeDefined();
    expect(modifyDelete.ids.incoming).toBeUndefined();
    const stages = await readStages(runner, modifyDelete);
    expect(stages.incoming).toBeUndefined();
  });

  it('lists the conflicted workbooks of the repository', async () => {
    expect(await listConflictedWorkbooks(runner, merge.dir)).toEqual(['added-both.xlsx', 'modify-delete.xlsx', 'multi-hunk.xlsx', 'sales-report.xlsx']);
  });

  it('refuses a file that is not conflicted, naming it', async () => {
    await writeFile(path.join(merge.dir, 'notes.xlsx'), 'x');
    await expect(readConflict(runner, path.join(merge.dir, 'notes.xlsx'))).rejects.toMatchObject({ code: ErrorCodes.notConflicted, filesChanged: false });
  });

  it('refuses a file outside any repository', async () => {
    const outside = await mkdtemp(path.join(tmpdir(), 'emr-norepo-'));
    try {
      await expect(readConflict(runner, path.join(outside, 'a.xlsx'))).rejects.toMatchObject({ code: ErrorCodes.notRepository });
    } finally {
      await rm(outside, { recursive: true, force: true });
    }
  });
});

describe('the operation in progress', () => {
  it('rebase: current is the branch being rebased onto, incoming is the commit being applied', async () => {
    const rebase = await repo('rebase', ['three-sheets']);
    const conflict = await readConflict(runner, file(rebase, 'three-sheets'));
    expect(conflict.operation.kind).toBe('rebase');
    expect(conflict.operation.currentRef).toBe('main');
    expect(conflict.operation.incomingRef).toMatch(/^[0-9a-f]{7,} \S/);
  });

  it('cherry-pick: current is HEAD, incoming is the picked commit', async () => {
    const pick = await repo('cherry-pick', ['three-sheets']);
    const conflict = await readConflict(runner, file(pick, 'three-sheets'));
    expect(conflict.operation.kind).toBe('cherry-pick');
    expect(conflict.operation.currentRef).toBe('main');
    expect(conflict.operation.incomingRef).toMatch(/^[0-9a-f]{7,} \S/);
  });

  it('stash pop: current is HEAD, incoming is the stash', async () => {
    const stash = await repo('stash-pop', ['three-sheets']);
    const conflict = await readConflict(runner, file(stash, 'three-sheets'));
    expect(conflict.operation).toEqual({ kind: 'stash', currentRef: 'main', incomingRef: 'stash' });
    const stages = await readStages(runner, conflict);
    expect(stages.base).toBeDefined();
  });

  it('a detached HEAD is named by its short commit', async () => {
    const merge = await repo('merge', ['same-cell']);
    await runner.run(merge.dir, ['merge', '--abort']);
    const head = (await runner.run(merge.dir, ['rev-parse', 'HEAD'])).stdout.toString().trim();
    await runner.run(merge.dir, ['checkout', '--quiet', '--detach', head]);
    await gitIn(merge.dir)('commit', '--quiet', '--allow-empty', '-m', 'detached work');
    const operation = await detectOperation(runner, merge.dir);
    expect(operation.kind).toBe('stash');
    expect(operation.currentRef).toMatch(/^[0-9a-f]{7,}$/);
  });

  it('reads a revert in progress', async () => {
    const dir = path.join(root.current, `repo-${counter++}`);
    const git = gitIn(dir);
    await runner.run(root.current, ['init', '--quiet', '-b', 'main', dir]);
    await writeFile(path.join(dir, 'a.xlsx'), 'one');
    await git('add', '.');
    await git('commit', '--quiet', '-m', 'one');
    await writeFile(path.join(dir, 'a.xlsx'), 'two');
    await git('commit', '--quiet', '-am', 'two');
    await writeFile(path.join(dir, 'a.xlsx'), 'three');
    await git('commit', '--quiet', '-am', 'three');
    const reverted = await git('revert', '--no-edit', 'HEAD~1');
    expect(reverted.code).not.toBe(0);
    const operation = await detectOperation(runner, dir);
    expect(operation.kind).toBe('revert');
    expect(operation.incomingRef).toMatch(/^revert of [0-9a-f]{7,} two$/);
    expect(await listConflictedWorkbooks(runner, dir)).toEqual(['a.xlsx']);
  });
});

describe('file names that are not plain', () => {
  it('reads a conflicted file whose name contains pattern characters and spaces', async () => {
    const dir = path.join(root.current, `repo-${counter++}`);
    const git = gitIn(dir);
    await runner.run(root.current, ['init', '--quiet', '-b', 'main', dir]);
    const name = 'report [Q4] final.xlsx';
    await writeFile(path.join(dir, name), 'base');
    await writeFile(path.join(dir, 'other.xlsx'), 'other');
    await git('add', '.');
    await git('commit', '--quiet', '-m', 'base');
    await git('checkout', '--quiet', '-b', 'feature');
    await writeFile(path.join(dir, name), 'incoming');
    await git('commit', '--quiet', '-am', 'incoming');
    await git('checkout', '--quiet', 'main');
    await writeFile(path.join(dir, name), 'current');
    await git('commit', '--quiet', '-am', 'current');
    await git('merge', '--no-edit', 'feature');
    const conflict = await readConflict(runner, path.join(dir, name));
    expect(conflict.relative).toBe(name);
    const stages = await readStages(runner, conflict);
    expect(Buffer.from(stages.current as Uint8Array).toString()).toBe('current');
    expect(Buffer.from(stages.incoming as Uint8Array).toString()).toBe('incoming');
    await expect(readConflict(runner, path.join(dir, 'other.xlsx'))).rejects.toMatchObject({ code: ErrorCodes.notConflicted });
  });

  it('parses unmerged records, including spaces in names, and ignores junk', () => {
    const output = ['100644 aaaa 1\tdir/my file.xlsx', '100644 bbbb 2\tdir/my file.xlsx', 'junk', ''].join('\0');
    expect(parseUnmerged(output).get('dir/my file.xlsx')).toEqual({ 1: 'aaaa', 2: 'bbbb' });
  });
});

describe('resolving in git', () => {
  it('stages the written file, which ends the conflict', async () => {
    const merge = await repo('merge', ['same-cell']);
    const conflict = await readConflict(runner, file(merge, 'same-cell'));
    await writeFile(conflict.absolute, 'resolved');
    await stageFile(runner, conflict);
    expect(await readStageIds(runner, conflict.root, conflict.relative)).toBeUndefined();
    expect((await runner.run(merge.dir, ['diff', '--cached', '--name-only'])).stdout.toString()).toContain('same-cell');
  });

  it('deletes the file for a modify/delete resolution', async () => {
    const merge = await repo('merge', ['modify-delete']);
    const conflict = await readConflict(runner, file(merge, 'modify-delete'));
    await removeFile(runner, conflict);
    expect(await readStageIds(runner, conflict.root, conflict.relative)).toBeUndefined();
    await expect(readStage(runner, conflict, 2)).rejects.toMatchObject({ code: ErrorCodes.gitFailed });
  });

  it('notices that the merge was aborted or resolved elsewhere, and leaves everything as it was', async () => {
    const merge = await repo('merge', ['same-cell']);
    const conflict = await readConflict(runner, file(merge, 'same-cell'));
    await verifyUnchanged(runner, conflict);
    await runner.run(merge.dir, ['merge', '--abort']);
    await expect(verifyUnchanged(runner, conflict)).rejects.toMatchObject({ code: ErrorCodes.indexChanged, filesChanged: false });
  });

  it('notices that the stages changed', async () => {
    const merge = await repo('merge', ['same-cell']);
    const conflict = await readConflict(runner, file(merge, 'same-cell'));
    await runner.run(merge.dir, ['checkout', '--ours', '--', 'same-cell.xlsx']);
    await runner.run(merge.dir, ['add', 'same-cell.xlsx']);
    await expect(verifyUnchanged(runner, conflict)).rejects.toMatchObject({ code: ErrorCodes.indexChanged });
  });

  it('reports a failed git add or git rm as a typed error that says the file may have changed', async () => {
    const merge = await repo('merge', ['same-cell']);
    const conflict = await readConflict(runner, file(merge, 'same-cell'));
    const failing = stub(() => ({ code: 1, stderr: 'fatal: /secret/path' }));
    for (const act of [stageFile, removeFile]) {
      try {
        await act(failing, conflict);
        expect.unreachable();
      } catch (error: unknown) {
        expect(error).toMatchObject({ code: ErrorCodes.gitFailed, filesChanged: true, retryable: true });
        expect((error as Error).message).not.toContain('secret');
      }
    }
  });
});

describe('failure injection', () => {
  it('reports git that is not installed, as retryable and with what to do', async () => {
    const missing = createGitRunner(path.join(root.current, 'no-such-git'));
    await expect(missing.run(root.current, ['--version'])).rejects.toMatchObject({ code: ErrorCodes.gitMissing, filesChanged: false, retryable: true });
    await expect(readConflict(missing, path.join(root.current, 'a.xlsx'))).rejects.toMatchObject({ code: ErrorCodes.gitMissing });
  });

  it('returns the exit code of a git that fails, and reports one that cannot be started', async () => {
    const node = createGitRunner(process.execPath);
    expect((await node.run(root.current, ['-e', 'process.exit(3)'])).code).toBe(3);
    const folder = createGitRunner(root.current);
    await expect(folder.run(root.current, [])).rejects.toBeInstanceOf(ExcelMergeError);
  });

  it('reports a git failure while finding the repository without copying its output', async () => {
    await expect(findRepository(stub(() => ({ code: 128, stderr: 'fatal: detected dubious ownership in /secret' })), path.join(root.current, 'a.xlsx'))).rejects.toMatchObject({ code: ErrorCodes.gitFailed });
    await expect(findRepository(stub(() => ({ code: 128, stderr: 'fatal: not a git repository' })), path.join(root.current, 'a.xlsx'))).rejects.toMatchObject({ code: ErrorCodes.notRepository });
  });

  it('reports Git LFS that is missing, whether git says so or returns a pointer instead of the file', async () => {
    const conflict = { root: root.current, relative: 'a.xlsx', absolute: path.join(root.current, 'a.xlsx'), ids: { base: undefined, current: 'x', incoming: 'y' }, operation: { kind: 'merge' as const, currentRef: 'main', incomingRef: 'f' } };
    await expect(readStage(stub(() => ({ code: 128, stderr: 'git-lfs: command not found' })), conflict, 2)).rejects.toMatchObject({ code: ErrorCodes.lfsFailed, retryable: true });
    const pointer = 'version https://git-lfs.github.com/spec/v1\noid sha256:abc\nsize 123\n';
    await expect(readStage(stub(() => ({ stdout: Buffer.from(pointer) })), conflict, 3)).rejects.toMatchObject({ code: ErrorCodes.lfsFailed });
    await expect(readStage(stub(() => ({ code: 128, stderr: 'fatal: bad object' })), conflict, 2)).rejects.toMatchObject({ code: ErrorCodes.gitFailed });
    expect([...(await readStage(stub(() => ({ stdout: Buffer.from([1, 2, 3]) })), conflict, 2))]).toEqual([1, 2, 3]);
  });

  it('reports a failed index read and a failed listing', async () => {
    const failing = stub(() => ({ code: 128, stderr: 'fatal' }));
    await expect(readStageIds(failing, root.current, 'a.xlsx')).rejects.toMatchObject({ code: ErrorCodes.gitFailed });
    await expect(listConflictedWorkbooks(failing, root.current)).rejects.toMatchObject({ code: ErrorCodes.gitFailed });
  });

  it('falls back to short commits when a name cannot be found', async () => {
    const empty = stub((args) => (args.includes('--short') ? { stdout: Buffer.from('abc1234\n') } : args.includes('MERGE_HEAD') ? { stdout: Buffer.from(`${'f'.repeat(40)}\n`) } : { code: 1 }));
    const operation = await detectOperation(empty, root.current);
    expect(operation).toEqual({ kind: 'merge', currentRef: 'abc1234', incomingRef: 'abc1234' });
  });
});
