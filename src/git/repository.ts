import { readFile } from 'node:fs/promises';
import * as path from 'node:path';
import { ErrorCodes, ExcelMergeError } from '../shared/errors';
import { failed, text, type GitResult, type GitRunner } from './runner';

/**
 * Reads a conflicted workbook out of the git index and puts the result back. Stages are the three
 * versions git keeps while a path is unmerged: 1 = base, 2 = "ours" (current), 3 = "theirs"
 * (incoming). In a rebase "ours" is the branch being rebased onto.
 */

export interface StageIds {
  readonly base: string | undefined;
  readonly current: string | undefined;
  readonly incoming: string | undefined;
}

export type OperationKind = 'merge' | 'rebase' | 'cherry-pick' | 'revert' | 'stash';

export interface GitOperation {
  readonly kind: OperationKind;
  /** The real branch or commit name of stage 2 (current). */
  readonly currentRef: string;
  /** The real branch or commit name of stage 3 (incoming). */
  readonly incomingRef: string;
}

export interface ConflictedFile {
  readonly root: string;
  /** Path relative to the repository root, with `/` separators, as git writes it. */
  readonly relative: string;
  readonly absolute: string;
  readonly ids: StageIds;
  readonly operation: GitOperation;
}

export const WORKBOOK_EXTENSIONS: readonly string[] = ['.xlsx', '.xlsm'];

const LFS_POINTER = 'version https://git-lfs.github.com/spec/v1';

/** `:(literal)` keeps git from reading `*` or `[` in a file name as a pattern. */
function literal(relative: string): string {
  return `:(literal)${relative}`;
}

function nearestExistingFolder(file: string): string {
  return path.dirname(file);
}

export async function findRepository(runner: GitRunner, file: string): Promise<{ root: string; relative: string }> {
  const folder = nearestExistingFolder(file);
  const result = await runner.run(folder, ['rev-parse', '--show-toplevel', '--show-prefix']);
  if (result.code !== 0) {
    if (/not a git repository/i.test(result.stderr)) {
      throw new ExcelMergeError(ErrorCodes.notRepository, `${path.basename(file)} is not inside a git repository.`, { filesChanged: false, nextStep: 'Open the repository folder in VS Code, or choose a workbook that is in a repository.' });
    }
    throw failed('find the repository', result);
  }
  const [top = '', prefix = ''] = text(result).split(/\r?\n/);
  return { root: path.normalize(top), relative: `${prefix}${path.basename(file)}` };
}

/** Parses `git ls-files -u -z` output into the stages of each path. */
export function parseUnmerged(output: string): Map<string, { 1?: string; 2?: string; 3?: string }> {
  const byPath = new Map<string, { 1?: string; 2?: string; 3?: string }>();
  for (const record of output.split('\0')) {
    if (record === '') {
      continue;
    }
    const match = /^\d+ ([0-9a-f]+) ([123])\t([\s\S]+)$/.exec(record);
    if (match === null) {
      continue;
    }
    const stages = byPath.get(match[3] as string) ?? {};
    stages[Number(match[2]) as 1 | 2 | 3] = match[1] as string;
    byPath.set(match[3] as string, stages);
  }
  return byPath;
}

export async function readStageIds(runner: GitRunner, root: string, relative: string): Promise<StageIds | undefined> {
  const result = await runner.run(root, ['ls-files', '-u', '-z', '--', literal(relative)]);
  if (result.code !== 0) {
    throw failed('read the index', result);
  }
  const stages = parseUnmerged(result.stdout.toString('utf8')).get(relative);
  return stages === undefined ? undefined : { base: stages[1], current: stages[2], incoming: stages[3] };
}

/** Workbooks (`.xlsx`, `.xlsm`) with an unresolved conflict in the repository at `root`, relative to it. */
export async function listConflictedWorkbooks(runner: GitRunner, root: string): Promise<string[]> {
  const result = await runner.run(root, ['ls-files', '-u', '-z']);
  if (result.code !== 0) {
    throw failed('list the conflicted files', result);
  }
  return [...parseUnmerged(result.stdout.toString('utf8')).keys()].filter((file) => WORKBOOK_EXTENSIONS.includes(path.extname(file).toLowerCase())).sort();
}

async function optional(runner: GitRunner, root: string, args: readonly string[]): Promise<string | undefined> {
  const result = await runner.run(root, args);
  return result.code === 0 && text(result) !== '' ? text(result) : undefined;
}

async function nameFor(runner: GitRunner, root: string, revision: string): Promise<string> {
  const refs = await optional(runner, root, ['for-each-ref', '--points-at', revision, '--format=%(refname)', 'refs/heads', 'refs/remotes']);
  const names = (refs ?? '').split(/\r?\n/).filter((name) => name !== '');
  const branch = names.find((name) => name.startsWith('refs/heads/'));
  if (branch !== undefined) {
    return branch.slice('refs/heads/'.length);
  }
  const remote = names.find((name) => !name.endsWith('/HEAD'));
  if (remote !== undefined) {
    return remote.slice('refs/remotes/'.length);
  }
  return (await optional(runner, root, ['rev-parse', '--short', revision])) ?? revision.slice(0, 7);
}

async function commitLabel(runner: GitRunner, root: string, revision: string): Promise<string> {
  const shown = await optional(runner, root, ['show', '-s', '--format=%h %s', revision]);
  return shown === undefined ? revision.slice(0, 7) : shown.slice(0, 70);
}

async function headName(runner: GitRunner, root: string): Promise<string> {
  return (await optional(runner, root, ['symbolic-ref', '-q', '--short', 'HEAD'])) ?? (await nameFor(runner, root, 'HEAD'));
}

async function gitFile(gitDir: string, ...names: string[]): Promise<string | undefined> {
  try {
    return (await readFile(path.join(gitDir, ...names), 'utf8')).trim();
  } catch (error: unknown) {
    if (error instanceof Error && 'code' in error && (error.code === 'ENOENT' || error.code === 'EISDIR')) {
      return undefined;
    }
    throw error;
  }
}

/** What git is doing in the repository, with the real names of both sides. */
export async function detectOperation(runner: GitRunner, root: string): Promise<GitOperation> {
  const gitDir = (await optional(runner, root, ['rev-parse', '--absolute-git-dir'])) ?? path.join(root, '.git');
  const verify = (name: string): Promise<string | undefined> => optional(runner, root, ['rev-parse', '-q', '--verify', name]);

  const mergeHead = await verify('MERGE_HEAD');
  if (mergeHead !== undefined) {
    const message = (await gitFile(gitDir, 'MERGE_MSG'))?.split(/\r?\n/)[0] ?? '';
    const named = /^Merge (?:branch|tag|commit|remote-tracking branch) '([^']+)'/.exec(message);
    return { kind: 'merge', currentRef: await headName(runner, root), incomingRef: named?.[1] ?? (await nameFor(runner, root, mergeHead)) };
  }

  const rebaseDir = (await gitFile(gitDir, 'rebase-merge', 'onto')) !== undefined ? 'rebase-merge' : (await gitFile(gitDir, 'rebase-apply', 'onto')) !== undefined ? 'rebase-apply' : undefined;
  if (rebaseDir !== undefined) {
    const onto = (await gitFile(gitDir, rebaseDir, 'onto')) as string;
    const applying = (await verify('REBASE_HEAD')) ?? (await gitFile(gitDir, rebaseDir, 'original-commit'));
    return { kind: 'rebase', currentRef: await nameFor(runner, root, onto), incomingRef: applying === undefined ? 'the commit being applied' : await commitLabel(runner, root, applying) };
  }

  const pick = await verify('CHERRY_PICK_HEAD');
  if (pick !== undefined) {
    return { kind: 'cherry-pick', currentRef: await headName(runner, root), incomingRef: await commitLabel(runner, root, pick) };
  }
  const revert = await verify('REVERT_HEAD');
  if (revert !== undefined) {
    return { kind: 'revert', currentRef: await headName(runner, root), incomingRef: `revert of ${await commitLabel(runner, root, revert)}` };
  }
  return { kind: 'stash', currentRef: await headName(runner, root), incomingRef: 'stash' };
}

export async function readConflict(runner: GitRunner, file: string): Promise<ConflictedFile> {
  const { root, relative } = await findRepository(runner, file);
  const ids = await readStageIds(runner, root, relative);
  if (ids === undefined) {
    throw new ExcelMergeError(ErrorCodes.notConflicted, `${path.basename(file)} has no merge conflict in git.`, { filesChanged: false, nextStep: 'Choose a workbook listed under Merge Changes in Source Control.' });
  }
  const operation = await detectOperation(runner, root);
  return { root, relative, absolute: path.join(root, ...relative.split('/')), ids, operation };
}

function lfsError(): ExcelMergeError {
  return new ExcelMergeError(ErrorCodes.lfsFailed, 'The workbook is stored with Git LFS and could not be fetched.', {
    filesChanged: false,
    nextStep: 'Install Git LFS and run "git lfs pull", then try again.',
    retryable: true,
  });
}

/** Reads one stage as bytes, with Git LFS pointers replaced by the real file (`--filters`). */
export async function readStage(runner: GitRunner, conflict: ConflictedFile, stage: 1 | 2 | 3): Promise<Uint8Array> {
  const result: GitResult = await runner.run(conflict.root, ['cat-file', '--filters', `:${stage}:${conflict.relative}`]);
  if (result.code !== 0) {
    if (/lfs/i.test(result.stderr)) {
      throw lfsError();
    }
    throw failed(`read the ${stage === 1 ? 'base' : stage === 2 ? 'current' : 'incoming'} version of the workbook`, result);
  }
  const bytes = result.stdout;
  if (bytes.length < 1024 && bytes.toString('latin1').startsWith(LFS_POINTER)) {
    throw lfsError();
  }
  return new Uint8Array(bytes.buffer, bytes.byteOffset, bytes.byteLength);
}

export interface Stages {
  readonly base: Uint8Array | undefined;
  readonly current: Uint8Array | undefined;
  readonly incoming: Uint8Array | undefined;
}

export async function readStages(runner: GitRunner, conflict: ConflictedFile): Promise<Stages> {
  const read = (id: string | undefined, stage: 1 | 2 | 3): Promise<Uint8Array | undefined> => (id === undefined ? Promise.resolve(undefined) : readStage(runner, conflict, stage));
  const [base, current, incoming] = await Promise.all([read(conflict.ids.base, 1), read(conflict.ids.current, 2), read(conflict.ids.incoming, 3)]);
  return { base, current, incoming };
}

/** Throws when the merge was aborted, resolved elsewhere, or the stages changed since they were read. */
export async function verifyUnchanged(runner: GitRunner, conflict: ConflictedFile): Promise<void> {
  const now = await readStageIds(runner, conflict.root, conflict.relative);
  const same = now !== undefined && now.base === conflict.ids.base && now.current === conflict.ids.current && now.incoming === conflict.ids.incoming;
  if (!same) {
    throw new ExcelMergeError(ErrorCodes.indexChanged, `The conflict in ${path.basename(conflict.absolute)} changed in git while the merge window was open (the merge was aborted, or the file was resolved elsewhere).`, {
      filesChanged: false,
      nextStep: 'Close the merge window. If the file is still conflicted, open it again to start from the current versions.',
    });
  }
}

/** Marks the file resolved: `git add`. */
export async function stageFile(runner: GitRunner, conflict: ConflictedFile): Promise<void> {
  const result = await runner.run(conflict.root, ['add', '--', literal(conflict.relative)]);
  if (result.code !== 0) {
    throw failed('stage the merged workbook', result, true);
  }
}

/** Resolves a modify/delete conflict by deleting the file: `git rm`. */
export async function removeFile(runner: GitRunner, conflict: ConflictedFile): Promise<void> {
  const result = await runner.run(conflict.root, ['rm', '-f', '--', literal(conflict.relative)]);
  if (result.code !== 0) {
    throw failed('delete the workbook', result, true);
  }
}
