import { execFile } from 'node:child_process';
import { ErrorCodes, ExcelMergeError } from '../shared/errors';

/**
 * Runs git with `execFile` and an argument array, never through a shell. Output is read as bytes
 * because workbooks are binary.
 */

export interface GitResult {
  readonly code: number;
  readonly stdout: Buffer;
  readonly stderr: string;
}

export interface GitRunner {
  /** Runs `git <args>` in `cwd`. A non-zero exit is returned, not thrown; only a failure to start git throws. */
  run(cwd: string, args: readonly string[]): Promise<GitResult>;
}

const MAX_OUTPUT = 1024 * 1024 * 1024;
const TIMEOUT_MS = 120_000;

export function createGitRunner(gitPath = 'git'): GitRunner {
  return {
    run: (cwd, args) =>
      new Promise((resolve, reject) => {
        execFile(
          gitPath,
          [...args],
          {
            cwd,
            encoding: 'buffer',
            maxBuffer: MAX_OUTPUT,
            timeout: TIMEOUT_MS,
            windowsHide: true,
            env: { ...process.env, GIT_TERMINAL_PROMPT: '0', GIT_OPTIONAL_LOCKS: '0', LC_ALL: 'C' },
          },
          (error, stdout, stderr) => {
            if (error === null) {
              resolve({ code: 0, stdout, stderr: stderr.toString('utf8') });
              return;
            }
            if (typeof error.code === 'number') {
              resolve({ code: error.code, stdout, stderr: stderr.toString('utf8') });
              return;
            }
            if (error.code === 'ENOENT') {
              reject(new ExcelMergeError(ErrorCodes.gitMissing, 'git was not found, so the conflict cannot be read.', { filesChanged: false, nextStep: 'Install git, or set "git.path" to its location, then try again.', retryable: true, cause: error }));
              return;
            }
            reject(new ExcelMergeError(ErrorCodes.gitFailed, 'git could not be started or did not finish in time.', { filesChanged: false, nextStep: 'Try again. If it keeps failing, show the log.', retryable: true, cause: error }));
          },
        );
      }),
  };
}

/** Text of a git result's stdout without the trailing newline. */
export function text(result: GitResult): string {
  return result.stdout.toString('utf8').replace(/\r?\n$/, '');
}

/** A typed error for a git command that exited non-zero. The stderr is not copied into it: it can contain paths. */
export function failed(what: string, result: GitResult, filesChanged = false): ExcelMergeError {
  return new ExcelMergeError(ErrorCodes.gitFailed, `git could not ${what}.`, {
    filesChanged,
    nextStep: 'Check the repository state in Source Control, then try again. Show the log for the git exit code.',
    retryable: true,
    cause: new Error(`git exited with ${result.code}`),
  });
}
