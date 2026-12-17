import { mkdir, readFile, writeFile } from 'node:fs/promises';
import * as path from 'node:path';
import { ErrorCodes, ExcelMergeError } from '../shared/errors';
import type { Translate } from '../shared/strings';
import { SESSION_FILE_SUFFIX } from './sessionFile';

/**
 * Development entry for the merge window: turns a generated fixture scenario into a merge session
 * file. The scenarios come from `test/fixtures/generated/manifest.json` (`npm run fixtures`); the
 * packaged extension does not contain them, so the command only works from a source checkout.
 */

export interface FixtureScenario {
  readonly id: string;
  readonly fileName: string;
  readonly description: string;
  readonly files: { readonly base?: string; readonly current?: string; readonly incoming?: string };
}

export async function listFixtureScenarios(root: string, t: Translate): Promise<FixtureScenario[]> {
  let text: string;
  try {
    text = await readFile(path.join(root, 'manifest.json'), 'utf8');
  } catch (error: unknown) {
    throw new ExcelMergeError(ErrorCodes.inputUnreadable, t('host.error.dev'), { filesChanged: false, nextStep: t('host.error.dev.next'), cause: error });
  }
  const manifest = JSON.parse(text) as { scenarios?: FixtureScenario[] };
  return (manifest.scenarios ?? []).filter((s) => s.files.current !== undefined || s.files.incoming !== undefined);
}

/** Writes the session file for a scenario and returns its path. The merged output goes next to it, never over a fixture. */
export async function createFixtureSession(scenario: FixtureScenario, root: string, outDir: string): Promise<string> {
  await mkdir(outDir, { recursive: true });
  const absolute = (file: string | undefined): string | undefined => (file === undefined ? undefined : path.resolve(root, file));
  const extension = path.extname(scenario.fileName);
  const descriptor = {
    version: 1,
    name: scenario.fileName,
    incomingRef: 'incoming',
    currentRef: 'current',
    base: absolute(scenario.files.base),
    current: absolute(scenario.files.current),
    incoming: absolute(scenario.files.incoming),
    output: path.join(outDir, `${scenario.id}-merged${extension}`),
  };
  const file = path.join(outDir, `${scenario.id}${SESSION_FILE_SUFFIX}`);
  await writeFile(file, JSON.stringify(descriptor, null, 2), 'utf8');
  return file;
}
