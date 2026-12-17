import * as assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { mkdtemp, readFile, rm, stat } from 'node:fs/promises';
import * as os from 'node:os';
import * as path from 'node:path';
import * as vscode from 'vscode';
import type { TestHooks } from '../../../src/extension';
import { createFixtureSession, listFixtureScenarios } from '../../../src/host/fixtureSession';
import { makeTranslate } from '../../../src/shared/strings';

const MERGE_VIEW_TYPE = 'sheetWeave.mergeWindow';

function extensionId(): string {
  const manifest: unknown = JSON.parse(readFileSync(path.resolve(__dirname, '..', '..', '..', '..', 'package.json'), 'utf8'));
  if (typeof manifest !== 'object' || manifest === null || !('publisher' in manifest) || !('name' in manifest)) {
    throw new Error('package.json has no publisher or name');
  }
  return `${String(manifest.publisher)}.${String(manifest.name)}`;
}

async function until(condition: () => boolean, what: string, timeoutMs = 20_000): Promise<void> {
  const start = Date.now();
  while (!condition()) {
    if (Date.now() - start > timeoutMs) {
      throw new Error(`Timed out waiting for ${what}`);
    }
    await new Promise((resolve) => setTimeout(resolve, 50));
  }
}

suite('Merge window', () => {
  let hooks: TestHooks;
  let work: string;
  let sessionFile: string;

  suiteSetup(async () => {
    const extension = vscode.extensions.getExtension<TestHooks>(extensionId());
    assert.ok(extension);
    hooks = await extension.activate();
    work = await mkdtemp(path.join(os.tmpdir(), 'excel-merge-window-'));
    const root = path.resolve(__dirname, '..', '..', '..', '..', 'test', 'fixtures', 'generated');
    const scenario = (await listFixtureScenarios(root, makeTranslate({}))).find((s) => s.id === 'three-sheets');
    assert.ok(scenario, 'run "npm run fixtures" first');
    sessionFile = await createFixtureSession(scenario, root, work);
    await vscode.workspace.getConfiguration('sheetWeave').update('confirmHunkActions', false, vscode.ConfigurationTarget.Global);
  });

  suiteTeardown(async () => {
    await vscode.workspace.getConfiguration('sheetWeave').update('confirmHunkActions', undefined, vscode.ConfigurationTarget.Global);
    await vscode.commands.executeCommand('workbench.action.closeAllEditors');
    await rm(work, { recursive: true, force: true });
  });

  test('contributes its settings with the documented defaults', () => {
    const config = vscode.workspace.getConfiguration('sheetWeave');
    assert.equal(config.inspect('autoMergeOneSided')?.defaultValue, false);
    assert.equal(config.inspect('theme')?.defaultValue, 'auto');
    assert.equal(config.inspect('confirmHunkActions')?.defaultValue, true);
  });

  test('registers the development command', async () => {
    assert.ok((await vscode.commands.getCommands(true)).includes('sheetWeave.openFixtureSession'));
  });

  test('opens a session file in the merge window, reading the workbooks in the worker thread', async () => {
    await vscode.commands.executeCommand('vscode.openWith', vscode.Uri.file(sessionFile), MERGE_VIEW_TYPE);
    await until(() => hooks.provider.open.size === 1, 'the merge document');
    const document = [...hooks.provider.open][0];
    assert.ok(document?.controller?.current);
    const snapshot = document.controller.current;
    assert.equal(snapshot.total, 7);
    assert.equal(snapshot.unresolved, 7);
    assert.deepEqual(
      snapshot.tabs.map((t) => t.name),
      ['Orders', 'Customers', 'Summary'],
    );
  });

  test('marks the document dirty on a resolution, saves a draft, and restores it when reopened', async () => {
    const document = [...hooks.provider.open][0];
    assert.ok(document?.controller);
    let changes = 0;
    const subscription = hooks.provider.onDidChangeCustomDocument(() => {
      changes++;
    });
    const id = document.controller.current?.conflicts.find((c) => c.scope === 'rows')?.id;
    assert.ok(id);
    await document.controller.handle({ type: 'resolve', id, action: 'incoming' });
    subscription.dispose();
    assert.equal(changes, 1);
    assert.equal(document.controller.current?.unresolved, 6);

    await hooks.provider.saveCustomDocument(document);
    assert.ok((await stat(document.draftPath)).isFile());
    assert.doesNotMatch(await readFile(document.draftPath, 'utf8'), /CUST|Acme/, 'a draft holds ids and actions, never cell values');

    await vscode.commands.executeCommand('workbench.action.closeAllEditors');
    await until(() => hooks.provider.open.size === 0, 'the document to close');
    await vscode.commands.executeCommand('vscode.openWith', vscode.Uri.file(sessionFile), MERGE_VIEW_TYPE);
    await until(() => hooks.provider.open.size === 1, 'the document to reopen');
    const reopened = [...hooks.provider.open][0];
    assert.equal(reopened?.controller?.current?.unresolved, 6);
  });

  test('Accept Merge is refused with a clear error while conflicts remain, and writes nothing', async () => {
    const document = [...hooks.provider.open][0];
    assert.ok(document?.controller);
    await assert.rejects(document.controller.handle({ type: 'acceptMerge' }), /unresolved/);
    await assert.rejects(stat(document.source.output), { code: 'ENOENT' });
  });

  test('refuses a session file that is not valid, without changing anything', async () => {
    const bad = vscode.Uri.file(path.join(work, 'bad.sheetweave.json'));
    await vscode.workspace.fs.writeFile(bad, Buffer.from('{"version": 7}'));
    // VS Code may reject or show its own error; either way no merge document may be created.
    await Promise.resolve(vscode.commands.executeCommand('vscode.openWith', bad, MERGE_VIEW_TYPE)).catch(() => undefined);
    assert.equal(hooks.provider.open.size, 1);
  });
});
