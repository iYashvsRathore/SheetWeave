import * as os from 'node:os';
import * as path from 'node:path';
import { mkdtemp, rm } from 'node:fs/promises';
import { runTests } from '@vscode/test-electron';

/**
 * Launches VS Code with the extension under development and runs the mocha suite.
 * Defaults to the minimum supported VS Code version from package.json `engines.vscode`;
 * set VSCODE_TEST_VERSION (for example `stable`) to test another build.
 */
const MINIMUM_VSCODE_VERSION = '1.150.0';

async function main(): Promise<void> {
  // The bundle lives at out/test/integration/runTest.js.
  const extensionDevelopmentPath = path.resolve(__dirname, '..', '..', '..');
  const extensionTestsPath = path.resolve(__dirname, 'suite', 'index.js');
  const userDataDir = await mkdtemp(path.join(os.tmpdir(), 'excel-merge-it-'));
  try {
    await runTests({
      version: process.env.VSCODE_TEST_VERSION ?? MINIMUM_VSCODE_VERSION,
      extensionDevelopmentPath,
      extensionTestsPath,
      launchArgs: [
        '--disable-extensions',
        '--disable-workspace-trust',
        '--skip-welcome',
        '--skip-release-notes',
        `--user-data-dir=${userDataDir}`,
      ],
    });
  } finally {
    await rm(userDataDir, { recursive: true, force: true });
  }
}

main().catch((error: unknown) => {
  console.error('Integration tests failed:', error);
  process.exitCode = 1;
});
