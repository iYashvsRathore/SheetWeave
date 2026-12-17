import { mkdtemp, readFile, readdir, rm, stat, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import * as path from 'node:path';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { displayText } from '../../../src/engine';
import { createGitRunner, readStageIds, type GitResult } from '../../../src/git';
import { MergeController } from '../../../src/host/controller';
import { GitSource } from '../../../src/host/sessionSource';
import { readWorkbook } from '../../../src/ooxml';
import { ErrorCodes } from '../../../src/shared/errors';
import { makeTranslate } from '../../../src/shared/strings';
import { buildScenarioFiles, scenarioById } from '../../fixtures/generator/index';
import { createSampleRepo, type SampleRepoMode, type SampleRepoResult } from '../../fixtures/generator/sampleRepo';
import { Fake } from './fakeDeps';

/** Resolving real git conflicts end to end: git stages in, merged workbook out, `git add`, and git carries on. */

const root = { current: '' };
beforeAll(async () => {
  root.current = await mkdtemp(path.join(tmpdir(), 'emr-e2e-'));
});
afterAll(async () => {
  await rm(root.current, { recursive: true, force: true });
});

const runner = createGitRunner();
const t = makeTranslate({});
let counter = 0;

async function repo(mode: SampleRepoMode, id: string): Promise<{ result: SampleRepoResult; file: string }> {
  const result = await createSampleRepo({ outDir: path.join(root.current, `repo-${counter++}`), mode, scenarios: [scenarioById(id)] });
  return { result, file: path.join(result.dir, scenarioById(id).fileName) };
}

interface Window {
  readonly fake: Fake;
  readonly controller: MergeController;
  readonly source: GitSource;
  readonly backups: string;
}

async function open(file: string, tweak: (fake: Fake) => void = () => undefined): Promise<Window> {
  const source = await GitSource.open(runner, file, t);
  const fake = new Fake('same-cell');
  fake.settings = { ...fake.settings, confirmHunkActions: false };
  tweak(fake);
  const backups = path.join(root.current, `backups-${counter++}`);
  const deps = {
    ...fake.deps(),
    readInputs: () => source.read(),
    target: () => source.output,
    backupDir: () => backups,
    beforeAccept: async () => {
      fake.verified++;
      await source.verify();
    },
    afterAccept: (target: string, action: 'write' | 'delete') => source.finish(target, action),
  };
  const controller = new MergeController(deps);
  await controller.start(await source.read());
  await controller.handle({ type: 'ready' });
  return { fake, controller, source, backups };
}

const git = (dir: string, ...args: string[]): Promise<GitResult> => runner.run(dir, ['-c', 'user.name=t', '-c', 'user.email=t@example.invalid', '-c', 'core.editor=true', '-c', 'commit.gpgsign=false', ...args]);

function texts(bytes: Uint8Array): string[][] {
  return (readWorkbook(bytes).model.sheets[0]?.rows ?? []).map((row) => row.map((cell) => displayText(cell)));
}

describe('a merge, resolved end to end', () => {
  it('shows the real branch names, writes the merged workbook, stages it, and lets git finish the merge', async () => {
    const { result, file } = await repo('merge', 'same-cell');
    const { fake, controller } = await open(file);
    expect(fake.posts.find((m) => m.type === 'snapshot')).toMatchObject({ snapshot: { incomingRef: 'feature/q4', currentRef: 'main', unresolved: 1 } });

    await controller.handle({ type: 'applyScope', scope: 'workbook', action: 'incoming' });
    await controller.handle({ type: 'acceptMerge' });

    expect(fake.verified).toBe(1);
    expect(fake.infos.at(-1)).toContain('Backup of the previous file');
    expect(await readStageIds(runner, result.dir, 'same-cell.xlsx')).toBeUndefined();
    const merged = await readFile(file);
    expect(texts(merged)).toEqual(texts(buildScenarioFiles(scenarioById('same-cell')).incoming as Uint8Array));
    expect((await git(result.dir, 'diff', '--cached', '--name-only')).stdout.toString()).toContain('same-cell.xlsx');

    const commit = await git(result.dir, 'commit', '--no-edit');
    expect(commit.code).toBe(0);
    expect((await git(result.dir, 'log', '--merges', '--format=%s')).stdout.toString()).toContain('feature/q4');
    expect((await git(result.dir, 'status', '--porcelain')).stdout.toString().trim()).toBe('');
  });

  it('backs the working file up before replacing it, outside the repository', async () => {
    const { result, file } = await repo('merge', 'same-cell');
    const { controller, backups } = await open(file);
    const before = await readFile(file);
    await controller.handle({ type: 'applyScope', scope: 'workbook', action: 'current' });
    await controller.handle({ type: 'acceptMerge' });
    const saved = await readdir(backups);
    expect(saved).toHaveLength(1);
    expect(await readFile(path.join(backups, saved[0] as string))).toEqual(before);
    expect(path.relative(result.dir, backups).startsWith('..')).toBe(true);
  });
});

describe('a rebase, resolved end to end', () => {
  it('labels current as the branch rebased onto, and git continues the rebase afterwards', async () => {
    const { result, file } = await repo('rebase', 'same-cell');
    const { fake, controller } = await open(file);
    expect(fake.posts.find((m) => m.type === 'snapshot')).toMatchObject({ snapshot: { currentRef: 'main' } });
    await controller.handle({ type: 'applyScope', scope: 'workbook', action: 'combination-current-first' });
    await controller.handle({ type: 'acceptMerge' });
    const next = await git(result.dir, 'rebase', '--continue');
    expect(next.code).toBe(0);
    expect((await git(result.dir, 'status', '--porcelain', '--branch')).stdout.toString()).toContain('feature/q4');
  });
});

describe('a cherry-pick and a stash pop', () => {
  it('resolve and stage the same way', async () => {
    for (const mode of ['cherry-pick', 'stash-pop'] as const) {
      const { result, file } = await repo(mode, 'same-cell');
      const { controller } = await open(file);
      await controller.handle({ type: 'applyScope', scope: 'workbook', action: 'incoming' });
      await controller.handle({ type: 'acceptMerge' });
      expect(await readStageIds(runner, result.dir, 'same-cell.xlsx')).toBeUndefined();
    }
  });
});

describe('add/add and modify/delete', () => {
  it('merges two workbooks added with the same name (no base)', async () => {
    const { result, file } = await repo('merge', 'add-add');
    const { fake, controller } = await open(file);
    expect(fake.last.hasBase).toBe(false);
    await controller.handle({ type: 'applyScope', scope: 'workbook', action: 'combination-incoming-first' });
    await controller.handle({ type: 'acceptMerge' });
    expect(await readStageIds(runner, result.dir, 'added-both.xlsx')).toBeUndefined();
    expect(readWorkbook(await readFile(file)).model.sheets.length).toBeGreaterThan(0);
  });

  it('keeps the modified version when the other side deleted the file', async () => {
    const { result, file } = await repo('merge', 'modify-delete');
    const { fake, controller } = await open(file);
    expect(fake.last.fileConflict?.scope).toBe('file');
    await controller.handle({ type: 'resolve', id: fake.last.fileConflict?.id ?? '', action: 'current' });
    await controller.handle({ type: 'acceptMerge' });
    expect(await readStageIds(runner, result.dir, 'modify-delete.xlsx')).toBeUndefined();
    expect(Buffer.from(await readFile(file)).equals(Buffer.from(buildScenarioFiles(scenarioById('modify-delete')).current as Uint8Array))).toBe(true);
    expect((await git(result.dir, 'ls-files', '--', 'modify-delete.xlsx')).stdout.toString()).toContain('modify-delete.xlsx');
  });

  it('deletes the file, with a backup, when the deleting side is chosen', async () => {
    const { result, file } = await repo('merge', 'modify-delete');
    const { fake, controller, backups } = await open(file);
    const before = await readFile(file);
    await controller.handle({ type: 'resolve', id: fake.last.fileConflict?.id ?? '', action: 'incoming' });
    await controller.handle({ type: 'acceptMerge' });
    await expect(stat(file)).rejects.toMatchObject({ code: 'ENOENT' });
    expect(await readStageIds(runner, result.dir, 'modify-delete.xlsx')).toBeUndefined();
    expect((await git(result.dir, 'ls-files', '--', 'modify-delete.xlsx')).stdout.toString().trim()).toBe('');
    const saved = await readdir(backups);
    expect(await readFile(path.join(backups, saved[0] as string))).toEqual(before);
    expect(fake.confirms.at(-1)?.detail).toContain('The file will be deleted (git rm).');
  });
});

describe('failures leave the file and the index as they were', () => {
  it('refuses to write when the merge was aborted while the window was open', async () => {
    const { result, file } = await repo('merge', 'same-cell');
    const { fake, controller } = await open(file);
    await controller.handle({ type: 'applyScope', scope: 'workbook', action: 'incoming' });
    await git(result.dir, 'merge', '--abort');
    const before = await readFile(file);
    await expect(controller.handle({ type: 'acceptMerge' })).rejects.toMatchObject({ code: ErrorCodes.indexChanged, filesChanged: false });
    expect(await readFile(file)).toEqual(before);
    expect(fake.posts.at(-1)).toEqual({ type: 'busy', busy: false });
  });

  it('refuses to write while Excel has the workbook open (lock file), and stages nothing', async () => {
    const { result, file } = await repo('merge', 'same-cell');
    const { controller } = await open(file);
    await writeFile(path.join(result.dir, `~$${path.basename(file)}`), 'lock');
    await controller.handle({ type: 'applyScope', scope: 'workbook', action: 'incoming' });
    const before = await readFile(file);
    await expect(controller.handle({ type: 'acceptMerge' })).rejects.toMatchObject({ code: ErrorCodes.fileLocked });
    expect(await readFile(file)).toEqual(before);
    expect(await readStageIds(runner, result.dir, 'same-cell.xlsx')).toBeDefined();
  });

  it('refuses to write over a working file that changed after it was read', async () => {
    const { file } = await repo('merge', 'same-cell');
    const { controller } = await open(file);
    await controller.handle({ type: 'applyScope', scope: 'workbook', action: 'incoming' });
    await writeFile(file, 'edited elsewhere');
    await expect(controller.handle({ type: 'acceptMerge' })).rejects.toMatchObject({ code: ErrorCodes.fileChanged });
    expect(await readFile(file, 'utf8')).toBe('edited elsewhere');
  });

  it('keeps the merged file but reports it when git add fails, so the user can stage it by hand', async () => {
    const { result, file } = await repo('merge', 'same-cell');
    const source = await GitSource.open(runner, file, t);
    const fake = new Fake('same-cell');
    fake.settings = { ...fake.settings, confirmHunkActions: false };
    const controller = new MergeController({
      ...fake.deps(),
      readInputs: () => source.read(),
      target: () => source.output,
      backupDir: () => path.join(root.current, 'b'),
      afterAccept: async () => {
        await source.finish(file, 'write');
      },
    });
    await controller.start(await source.read());
    await controller.handle({ type: 'applyScope', scope: 'workbook', action: 'incoming' });
    await rm(path.join(result.dir, '.git', 'index.lock'), { force: true });
    await writeFile(path.join(result.dir, '.git', 'index.lock'), '');
    await expect(controller.handle({ type: 'acceptMerge' })).rejects.toMatchObject({ code: ErrorCodes.gitFailed, filesChanged: true });
    await rm(path.join(result.dir, '.git', 'index.lock'), { force: true });
  });

  it('Refresh reads the stages again from git', async () => {
    const { file } = await repo('merge', 'same-cell');
    const { fake, controller } = await open(file);
    await controller.handle({ type: 'refresh' });
    expect(fake.last.total).toBe(1);
    expect(fake.notices().at(-1)).toBe('Refreshed. The workbook has 1 conflict(s).');
  });
});
