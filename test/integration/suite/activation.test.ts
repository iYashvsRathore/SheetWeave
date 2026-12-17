import * as assert from 'node:assert/strict';
import * as path from 'node:path';
import { readFileSync } from 'node:fs';
import * as vscode from 'vscode';

/** Reads `publisher.name` from the manifest so the test follows publisher changes. */
function extensionId(): string {
  // The bundle runs from out/test/integration/suite.
  const manifest: unknown = JSON.parse(readFileSync(path.resolve(__dirname, '..', '..', '..', '..', 'package.json'), 'utf8'));
  if (typeof manifest !== 'object' || manifest === null || !('publisher' in manifest) || !('name' in manifest)) {
    throw new Error('package.json has no publisher or name');
  }
  return `${String(manifest.publisher)}.${String(manifest.name)}`;
}

const EXTENSION_ID = extensionId();

suite('Extension activation', () => {
  test('is installed and inactive until needed', () => {
    const extension = vscode.extensions.getExtension(EXTENSION_ID);
    assert.ok(extension, `${EXTENSION_ID} should be installed in the test instance`);
    assert.equal(extension.isActive, false, 'activation must be lazy');
  });

  test('activates and registers its commands', async () => {
    const extension = vscode.extensions.getExtension(EXTENSION_ID);
    assert.ok(extension);
    await extension.activate();
    assert.equal(extension.isActive, true);

    const commands = await vscode.commands.getCommands(true);
    assert.ok(commands.includes('sheetWeave.showLog'), 'sheetWeave.showLog should be registered');
  });

  test('Show Log command runs without error', async () => {
    await vscode.commands.executeCommand('sheetWeave.showLog');
  });
});
