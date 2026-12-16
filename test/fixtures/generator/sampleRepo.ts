import * as os from 'node:os';
import * as path from 'node:path';
import { execFile } from 'node:child_process';
import { appendFile, mkdir, mkdtemp, rm, writeFile } from 'node:fs/promises';
import { buildScenarioFiles, GENERATED_MARKER, prepareGeneratedDirectory, type ScenarioFiles, type Side } from './index';
import { expectedStages, SCENARIOS, type Scenario } from './scenarios';

/**
 * Creates a real git repository in which every sample scenario is left conflicted, using the
 * chosen git operation. Git is always called with execFile and an argument array.
 */

export const SAMPLE_REPO_MODES = ['merge', 'rebase', 'cherry-pick', 'stash-pop'] as const;
export type SampleRepoMode = (typeof SAMPLE_REPO_MODES)[number];

export const CURRENT_BRANCH = 'main';
export const INCOMING_BRANCH = 'feature/q4';

export interface SampleRepoOptions {
  readonly outDir: string;
  readonly mode: SampleRepoMode;
  /** Defaults to every scenario marked `inSampleRepo`. */
  readonly scenarios?: readonly Scenario[];
  readonly gitPath?: string;
}

export interface SampleRepoConflict {
  readonly path: string;
  readonly stages: readonly number[];
}

export interface SampleRepoResult {
  readonly dir: string;
  readonly mode: SampleRepoMode;
  readonly conflicts: readonly SampleRepoConflict[];
  /** What git calls "ours" (stage 2) and "theirs" (stage 3) for this operation. */
  readonly oursLabel: string;
  readonly theirsLabel: string;
}

interface GitResult {
  readonly code: number;
  readonly stdout: string;
  readonly stderr: string;
}

export class GitCommandError extends Error {
  constructor(
    readonly args: readonly string[],
    readonly result: GitResult,
  ) {
    super(`git ${args.join(' ')} exited with ${result.code}: ${result.stderr.trim() || result.stdout.trim()}`);
    this.name = 'GitCommandError';
  }
}

export function runGit(gitPath: string, cwd: string, args: readonly string[], env: NodeJS.ProcessEnv): Promise<GitResult> {
  return new Promise((resolve, reject) => {
    execFile(gitPath, [...args], { cwd, env, maxBuffer: 16 * 1024 * 1024, timeout: 120_000, windowsHide: true }, (error, stdout, stderr) => {
      if (error === null) {
        resolve({ code: 0, stdout, stderr });
        return;
      }
      if (typeof error.code === 'number') {
        resolve({ code: error.code, stdout, stderr });
        return;
      }
      if (error.code === 'ENOENT') {
        reject(new Error(`git was not found (${gitPath}). Install git or put it on PATH.`, { cause: error }));
        return;
      }
      reject(new Error(`git could not be started: ${error.message}`, { cause: error }));
    });
  });
}

/** Parses `git ls-files -u -z` output into path → sorted stages. */
export function parseUnmerged(output: string): SampleRepoConflict[] {
  const byPath = new Map<string, Set<number>>();
  for (const record of output.split('\0')) {
    if (record === '') {
      continue;
    }
    const match = /^\d+ [0-9a-f]+ ([123])\t(.+)$/.exec(record);
    if (match === null) {
      throw new Error(`Unexpected ls-files record: ${record}`);
    }
    const stages = byPath.get(match[2] as string) ?? new Set<number>();
    stages.add(Number(match[1]));
    byPath.set(match[2] as string, stages);
  }
  return [...byPath.entries()]
    .map(([file, stages]) => ({ path: file, stages: [...stages].sort() }))
    .sort((a, b) => a.path.localeCompare(b.path));
}

function scenariosFor(mode: SampleRepoMode, requested: readonly Scenario[] | undefined): Scenario[] {
  const list = [...(requested ?? SCENARIOS.filter((s) => s.inSampleRepo))];
  // git stash cannot carry a file deletion or a new file into a conflicted pop the way a
  // merge does, so stash-pop covers the content conflicts only.
  return mode === 'stash-pop' ? list.filter((s) => expectedStages(s.build()).length === 3) : list;
}

export async function createSampleRepo(options: SampleRepoOptions): Promise<SampleRepoResult> {
  const gitPath = options.gitPath ?? 'git';
  const dir = path.resolve(options.outDir);
  const scenarios = scenariosFor(options.mode, options.scenarios);
  const files = new Map(scenarios.map((s) => [s, buildScenarioFiles(s)]));

  // Isolate from the developer's global and system git configuration (hooks, signing, LFS).
  const configDir = await mkdtemp(path.join(os.tmpdir(), 'excel-merge-gitcfg-'));
  const emptyConfig = path.join(configDir, 'gitconfig');
  await writeFile(emptyConfig, '');
  const inherited = new Set(['GIT_DIR', 'GIT_WORK_TREE', 'GIT_INDEX_FILE', 'GIT_OBJECT_DIRECTORY', 'GIT_CEILING_DIRECTORIES']);
  const baseEnv: NodeJS.ProcessEnv = Object.fromEntries(Object.entries(process.env).filter(([key]) => !inherited.has(key)));
  Object.assign(baseEnv, {
    GIT_CONFIG_NOSYSTEM: '1',
    GIT_CONFIG_GLOBAL: emptyConfig,
    GIT_TERMINAL_PROMPT: '0',
    GIT_EDITOR: 'true',
    GIT_AUTHOR_NAME: 'Excel Merge Fixtures',
    GIT_AUTHOR_EMAIL: 'fixtures@example.invalid',
    GIT_COMMITTER_NAME: 'Excel Merge Fixtures',
    GIT_COMMITTER_EMAIL: 'fixtures@example.invalid',
  });
  let clock = 0;
  const git = async (args: readonly string[], allowed: readonly number[] = [0]): Promise<GitResult> => {
    clock++;
    const date = `2026-01-0${Math.min(clock, 9)}T12:00:00Z`;
    const result = await runGit(gitPath, dir, args, { ...baseEnv, GIT_AUTHOR_DATE: date, GIT_COMMITTER_DATE: date });
    if (!allowed.includes(result.code)) {
      throw new GitCommandError(args, result);
    }
    return result;
  };

  try {
    await prepareGeneratedDirectory(dir);
    await git(['init', '--quiet']);
    await git(['symbolic-ref', 'HEAD', `refs/heads/${CURRENT_BRANCH}`]);
    for (const [key, value] of [
      ['commit.gpgsign', 'false'],
      ['tag.gpgsign', 'false'],
      ['core.autocrlf', 'false'],
      ['core.safecrlf', 'false'],
      ['merge.renames', 'false'],
    ] as const) {
      await git(['config', '--local', key, value]);
    }
    await appendFile(path.join(dir, '.git', 'info', 'exclude'), `${GENERATED_MARKER}\n`);

    await writeFile(path.join(dir, '.gitattributes'), '*.xlsx binary\n*.xlsm binary\n');
    await writeFile(path.join(dir, 'README.md'), readme(options.mode, scenarios));
    await applySide(dir, scenarios, files, 'base');
    await git(['add', '--all']);
    await git(['commit', '--quiet', '-m', 'Base workbooks']);

    const oursLabel: string = CURRENT_BRANCH;
    let theirsLabel: string = INCOMING_BRANCH;
    if (options.mode === 'stash-pop') {
      await applySide(dir, scenarios, files, 'incoming');
      await git(['stash', 'push', '--quiet', '-m', 'Incoming: uncommitted Q4 edits']);
      await applySide(dir, scenarios, files, 'current');
      await git(['add', '--all']);
      await git(['commit', '--quiet', '-m', 'Current: month-end updates']);
      await git(['stash', 'pop'], [1]);
      theirsLabel = 'stash@{0}';
    } else {
      await git(['checkout', '--quiet', '-b', INCOMING_BRANCH]);
      await applySide(dir, scenarios, files, 'incoming');
      await git(['add', '--all']);
      await git(['commit', '--quiet', '-m', 'Incoming: Q4 updates']);
      await git(['checkout', '--quiet', CURRENT_BRANCH]);
      await applySide(dir, scenarios, files, 'current');
      await git(['add', '--all']);
      await git(['commit', '--quiet', '-m', 'Current: month-end updates']);
      if (options.mode === 'merge') {
        await git(['merge', '--no-ff', '--no-edit', INCOMING_BRANCH], [1]);
      } else if (options.mode === 'cherry-pick') {
        await git(['cherry-pick', INCOMING_BRANCH], [1]);
      } else {
        // Rebasing feature/q4 onto main: "ours" is main (the branch being rebased onto) and
        // "theirs" is the feature commit being replayed.
        await git(['checkout', '--quiet', INCOMING_BRANCH]);
        await git(['rebase', CURRENT_BRANCH], [1]);
      }
    }

    const conflicts = parseUnmerged((await git(['ls-files', '-u', '-z'])).stdout);
    verifyConflicts(scenarios, conflicts);
    return { dir, mode: options.mode, conflicts, oursLabel, theirsLabel };
  } finally {
    await rm(configDir, { recursive: true, force: true });
  }
}

async function applySide(dir: string, scenarios: readonly Scenario[], files: ReadonlyMap<Scenario, ScenarioFiles>, side: Side): Promise<void> {
  for (const scenario of scenarios) {
    const target = path.join(dir, scenario.fileName);
    const data = files.get(scenario)?.[side];
    if (data === undefined) {
      await rm(target, { force: true });
    } else {
      await mkdir(path.dirname(target), { recursive: true });
      await writeFile(target, data);
    }
  }
}

function verifyConflicts(scenarios: readonly Scenario[], conflicts: readonly SampleRepoConflict[]): void {
  const actual = new Map(conflicts.map((c) => [c.path, c.stages.join(',')]));
  const problems: string[] = [];
  for (const scenario of scenarios) {
    const expected = expectedStages(scenario.build()).join(',');
    const got = actual.get(scenario.fileName);
    if (got !== expected) {
      problems.push(`${scenario.fileName}: expected stages ${expected}, got ${got ?? 'none'}`);
    }
    actual.delete(scenario.fileName);
  }
  for (const extra of actual.keys()) {
    problems.push(`${extra}: unexpected conflict`);
  }
  if (problems.length > 0) {
    throw new Error(`Sample repository conflicts are not as expected:\n${problems.join('\n')}`);
  }
}

function readme(mode: SampleRepoMode, scenarios: readonly Scenario[]): string {
  const lines = [
    '# Excel Merge Resolver sample repository',
    '',
    `Generated by \`npm run sample-repo -- --mode ${mode}\`. The ${mode} leaves every workbook below conflicted.`,
    `Current (ours, stage 2) is \`${CURRENT_BRANCH}\`; incoming (theirs, stage 3) is ${mode === 'stash-pop' ? 'the stash' : `\`${INCOMING_BRANCH}\``}.`,
    '',
    '| File | Scenario |',
    '| --- | --- |',
    ...scenarios.map((s) => `| ${s.fileName} | ${s.description.replace(/\|/g, '\\|')} |`),
    '',
  ];
  return lines.join('\n');
}
