import * as assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { mkdtemp, readFile, readdir, rm, stat, writeFile } from 'node:fs/promises';
import * as os from 'node:os';
import * as path from 'node:path';
import * as vscode from 'vscode';
import type { TestHooks } from '../../../src/extension';
import { createGitRunner } from '../../../src/git';
import { conflictedWorkbooks, loadGitApi } from '../../../src/host/gitApi';
import { makeTranslate } from '../../../src/shared/strings';
import { scenarioById } from '../../fixtures/generator/index';
import { createSampleRepo } from '../../fixtures/generator/sampleRepo';

function extensionId(): string {
  const manifest: unknown = JSON.parse(readFileSync(path.resolve(__dirname, '..', '..', '..', '..', 'package.json'), 'utf8'));
  if (typeof manifest !== 'object' || manifest === null || !('publisher' in manifest) || !('name' in manifest)) {
    throw new Error('package.json has no publisher or name');
  }
  return `${String(manifest.publisher)}.${String(manifest.name)}`;
}

async function until(condition: () => boolean | Promise<boolean>, what: string, timeoutMs = 30_000): Promise<void> {
  const start = Date.now();
  while (!(await condition())) {
    if (Date.now() - start > timeoutMs) {
      throw new Error(`Timed out waiting for ${what}`);
    }
    await new Promise((resolve) => setTimeout(resolve, 100));
  }
}

/** Replaces functions on `vscode.window` (dialogs cannot be clicked in a test) and restores them afterwards. */
class WindowStubs {
  private readonly originals = new Map<string, unknown>();
  readonly errors: string[] = [];
  readonly warnings: { message: string; detail: string | undefined; buttons: string[] }[] = [];
  readonly infos: string[] = [];

  install(): void {
    const target = vscode.window as unknown as Record<string, unknown>;
    const set = (name: string, value: unknown): void => {
      this.originals.set(name, target[name]);
      Object.defineProperty(vscode.window, name, { value, configurable: true, writable: true });
    };
    set('showWarningMessage', (message: string, options: { detail?: string } | string, ...rest: unknown[]) => {
      const buttons = (typeof options === 'string' ? [options, ...rest] : rest).filter((b): b is string => typeof b === 'string');
      this.warnings.push({ message, detail: typeof options === 'object' ? options.detail : undefined, buttons });
      return Promise.resolve(buttons[0]);
    });
    set('showErrorMessage', (message: string) => {
      this.errors.push(message);
      return Promise.resolve(undefined);
    });
    set('showInformationMessage', (message: string) => {
      this.infos.push(message);
      return Promise.resolve(undefined);
    });
    set('showQuickPick', (items: unknown[]) => Promise.resolve(items[0]));
  }

  restore(): void {
    for (const [name, value] of this.originals) {
      Object.defineProperty(vscode.window, name, { value, configurable: true, writable: true });
    }
    this.originals.clear();
  }
}

suite('Git conflicts', () => {
  let hooks: TestHooks;
  let work: string;
  let repoDir: string;
  let file: string;
  const stubs = new WindowStubs();
  const runner = createGitRunner();
  const t = makeTranslate({});

  suiteSetup(async () => {
    const extension = vscode.extensions.getExtension<TestHooks>(extensionId());
    assert.ok(extension);
    hooks = await extension.activate();
    work = await mkdtemp(path.join(os.tmpdir(), 'excel-merge-git-'));
    const result = await createSampleRepo({ outDir: path.join(work, 'repo'), mode: 'merge', scenarios: [scenarioById('same-cell')] });
    repoDir = result.dir;
    file = path.join(repoDir, scenarioById('same-cell').fileName);
    await vscode.workspace.getConfiguration('sheetWeave').update('confirmHunkActions', false, vscode.ConfigurationTarget.Global);
    stubs.install();
  });

  suiteTeardown(async () => {
    stubs.restore();
    await vscode.workspace.getConfiguration('sheetWeave').update('confirmHunkActions', undefined, vscode.ConfigurationTarget.Global);
    await vscode.commands.executeCommand('workbench.action.closeAllEditors');
    // The Git extension still watches the repository, so Windows may refuse; the folder is in the OS temp directory.
    await rm(work, { recursive: true, force: true, maxRetries: 5, retryDelay: 300 }).catch(() => undefined);
  });

  test('contributes the commands and menus', async () => {
    const commands = await vscode.commands.getCommands(true);
    for (const id of ['sheetWeave.resolveConflict', 'sheetWeave.restoreBackup', 'sheetWeave.purgeBackups', 'sheetWeave.deleteDrafts']) {
      assert.ok(commands.includes(id), id);
    }
    const manifest = vscode.extensions.getExtension(extensionId())?.packageJSON as { contributes: { menus: Record<string, { command: string; when: string }[]> } };
    assert.ok(manifest.contributes.menus['scm/resourceState/context']?.some((m) => m.command === 'sheetWeave.resolveConflict' && m.when.includes('scmResourceGroup == merge')));
    assert.ok(manifest.contributes.menus['explorer/context']?.some((m) => m.command === 'sheetWeave.resolveConflict'));
    const customEditors = (vscode.extensions.getExtension(extensionId())?.packageJSON as { contributes: { customEditors: { viewType: string; priority: string }[] } }).contributes.customEditors;
    assert.ok(customEditors.some((e) => e.viewType === 'sheetWeave.openWith' && e.priority === 'option'), 'listed under Open With, never the default');
  });

  test('the built-in Git extension lists the conflicted workbook in its merge changes', async () => {
    const api = await loadGitApi(t);
    await api.openRepository(vscode.Uri.file(repoDir));
    await until(() => conflictedWorkbooks(api).some((c) => c.uri.fsPath.toLowerCase() === file.toLowerCase()), 'the Git extension to list the conflict');
    assert.ok(api.git.path.length > 0);
  });

  test('Resolve Excel Conflict opens the merge window from the git stages, with the real branch names', async () => {
    await vscode.commands.executeCommand('sheetWeave.resolveConflict', vscode.Uri.file(file));
    await until(() => hooks.provider.open.size === 1, 'the merge document');
    const document = [...hooks.provider.open][0];
    const snapshot = document?.controller?.current;
    assert.ok(snapshot);
    assert.equal(snapshot.incomingRef, 'feature/q4');
    assert.equal(snapshot.currentRef, 'main');
    assert.equal(snapshot.unresolved, 1);
  });

  test('Accept Merge writes the workbook, backs it up, and stages it in git', async () => {
    const document = [...hooks.provider.open][0];
    assert.ok(document?.controller);
    const before = await readFile(file);
    await document.controller.handle({ type: 'applyScope', scope: 'workbook', action: 'incoming' });
    await document.controller.handle({ type: 'acceptMerge' });
    const unmerged = await runner.run(repoDir, ['ls-files', '-u']);
    assert.equal(unmerged.stdout.toString().trim(), '', 'the conflict is resolved in the index');
    assert.notDeepEqual(await readFile(file), before);
    assert.ok(stubs.infos.some((m) => m.includes('Backup of the previous file')));
  });

  test('Restore Backup puts the workbook from before the merge back, after asking', async () => {
    const merged = await readFile(file);
    await vscode.commands.executeCommand('sheetWeave.restoreBackup');
    const restored = await readFile(file);
    assert.notDeepEqual(restored, merged);
    assert.ok(stubs.warnings.some((w) => w.message.startsWith('Replace ') && w.buttons.includes('Restore Backup')));
    assert.ok(stubs.infos.some((m) => m.startsWith('Restored the backup over')));
  });

  test('says clearly when the chosen file is not conflicted, not a workbook, or not in a repository', async () => {
    const clean = path.join(repoDir, 'clean.xlsx');
    await writeFile(clean, 'x');
    await vscode.commands.executeCommand('sheetWeave.resolveConflict', vscode.Uri.file(clean));
    const legacy = path.join(work, 'old.xls');
    await writeFile(legacy, 'x');
    await vscode.commands.executeCommand('sheetWeave.resolveConflict', vscode.Uri.file(legacy));
    const outside = path.join(work, 'outside.xlsx');
    await writeFile(outside, 'x');
    await vscode.commands.executeCommand('sheetWeave.resolveConflict', vscode.Uri.file(outside));
    assert.ok(stubs.errors.some((m) => /clean\.xlsx has no merge conflict/.test(m) && /not changed/.test(m)), stubs.errors.join(' | '));
    assert.ok(stubs.errors.some((m) => /old\.xls is not an \.xlsx or \.xlsm workbook/.test(m)));
    assert.ok(stubs.errors.some((m) => /outside\.xlsx is not inside a git repository/.test(m)));
  });

  test('reports a disabled or missing built-in Git extension, and changes nothing', async () => {
    const original = vscode.extensions.getExtension;
    const replace = (value: unknown): void => {
      Object.defineProperty(vscode.extensions, 'getExtension', { value, configurable: true, writable: true });
    };
    try {
      replace(() => undefined);
      await assert.rejects(loadGitApi(t), { code: 'EMR0601', filesChanged: false });
      replace(() => ({ isActive: true, exports: { enabled: false } }));
      await assert.rejects(loadGitApi(t), { code: 'EMR0601' });
      replace(() => ({ isActive: true, exports: { enabled: true, getAPI: () => { throw new Error('Git model not found'); } } }));
      await assert.rejects(loadGitApi(t), { code: 'EMR0601' });
      replace((id: string) => (id === 'vscode.git' ? undefined : original.call(vscode.extensions, id)));
      await vscode.commands.executeCommand('sheetWeave.resolveConflict');
      assert.ok(stubs.errors.some((m) => /built-in Git extension is disabled/.test(m) && /not changed/.test(m)), stubs.errors.join(' | '));
    } finally {
      replace(original);
    }
  });

  test('Delete Backups and Delete Drafts ask first and report what they removed', async () => {
    await vscode.commands.executeCommand('sheetWeave.purgeBackups');
    assert.ok(stubs.warnings.some((w) => w.message === 'Delete all backups?' && w.buttons.includes('Delete')));
    assert.ok(stubs.infos.some((m) => /^Deleted \d+ backup file\(s\)\.$/.test(m)));
    await vscode.commands.executeCommand('sheetWeave.deleteDrafts');
    assert.ok(stubs.infos.some((m) => m === 'There are no saved drafts.' || /^Deleted \d+ draft file\(s\)\.$/.test(m)));
    const storage = hooks.provider.storageFolder;
    assert.deepEqual(await readdir(path.join(storage, 'backups')), []);
    await assert.rejects(stat(path.join(storage, 'missing')));
  });
});
