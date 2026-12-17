import { randomBytes } from 'node:crypto';
import { rmSync } from 'node:fs';
import { mkdir, readFile, writeFile } from 'node:fs/promises';
import * as path from 'node:path';
import * as vscode from 'vscode';
import { ErrorCodes, ExcelMergeError } from '../shared/errors';
import { parseWebviewMessage, type HostMessage, type ThemeSetting } from '../shared/messages';
import { STRING_KEYS, STRINGS, type StringKey, type Translate } from '../shared/strings';
import type { GitRunner } from '../git';
import type { ErrorBoundary } from './errorBoundary';
import { MergeController, type ControllerDeps } from './controller';
import { deleteDraftFile, draftFile, readDraftFile, serialiseDraft, parseDraft, writeDraftFile } from './drafts';
import type { Draft } from './mergeService';
import type { ServiceApi } from './rpc';
import { parseDescriptor, SESSION_FILE_SUFFIX } from './sessionFile';
import { descriptorSource, GitSource, type SessionSource } from './sessionSource';
import { recordBackup } from './backups';
import { TemporaryCopies } from './temporaryCopies';
import { createNodeWorkerService } from './workerClient';

export const MERGE_VIEW_TYPE = 'sheetWeave.mergeWindow';

export interface EditorEnvironment {
  readonly context: vscode.ExtensionContext;
  readonly log: vscode.LogOutputChannel;
  readonly boundary: ErrorBoundary;
  /** The git runner for the configured git executable. */
  git(): GitRunner;
}

export const translate: Translate = (key, ...args) => vscode.l10n.t(STRINGS[key], ...args);

function localisedStrings(): Record<string, string> {
  return Object.fromEntries(STRING_KEYS.map((key: StringKey) => [key, vscode.l10n.t(STRINGS[key])]));
}

function settings(): { confirmHunkActions: boolean; autoMergeOneSided: boolean; theme: ThemeSetting } {
  const config = vscode.workspace.getConfiguration('sheetWeave');
  const theme = config.get<string>('theme', 'auto');
  return {
    confirmHunkActions: config.get<boolean>('confirmHunkActions', true),
    autoMergeOneSided: config.get<boolean>('autoMergeOneSided', false),
    theme: theme === 'light' || theme === 'dark' ? theme : 'auto',
  };
}

export class MergeDocument implements vscode.CustomDocument {
  readonly panels = new Set<vscode.WebviewPanel>();
  readonly copies: TemporaryCopies;
  controller: MergeController | undefined;
  onDispose: (() => void) | undefined;
  private closed = false;

  isDisposed(): boolean {
    return this.closed;
  }

  constructor(
    readonly uri: vscode.Uri,
    readonly source: SessionSource,
    readonly draftPath: string,
    copies: TemporaryCopies,
  ) {
    this.copies = copies;
  }

  post(message: HostMessage): void {
    for (const panel of this.panels) {
      void panel.webview.postMessage(message);
    }
  }

  dispose(): void {
    this.closed = true;
    this.controller?.dispose();
    void this.copies.dispose();
    this.onDispose?.();
  }
}

/** The custom editor that shows the merge window for a merge session file. */
export class MergeEditorProvider implements vscode.CustomEditorProvider<MergeDocument> {
  private readonly changed = new vscode.EventEmitter<vscode.CustomDocumentContentChangeEvent<MergeDocument>>();
  readonly onDidChangeCustomDocument = this.changed.event;
  private readonly documents = new Set<MergeDocument>();
  private readonly pending = new Map<string, GitSource>();
  private readonly storage: string;

  constructor(private readonly env: EditorEnvironment) {
    this.storage = env.context.globalStorageUri.fsPath;
  }

  /** The extension's storage folder (backups, drafts, copies), for tests. */
  get storageFolder(): string {
    return this.storage;
  }

  /** The documents currently open, for tests. */
  get open(): ReadonlySet<MergeDocument> {
    return this.documents;
  }

  /** Reads the conflict state from git for the command, so errors surface as the command's, before the editor opens. */
  async prepareGitConflict(uri: vscode.Uri): Promise<void> {
    const source = await GitSource.open(this.env.git(), uri.fsPath, translate);
    this.pending.set(uri.fsPath, source);
  }

  private async sourceFor(uri: vscode.Uri): Promise<SessionSource> {
    const t = translate;
    const prepared = this.pending.get(uri.fsPath);
    if (prepared !== undefined) {
      this.pending.delete(uri.fsPath);
      return prepared;
    }
    if (uri.fsPath.endsWith(SESSION_FILE_SUFFIX)) {
      const text = await readFile(uri.fsPath, 'utf8').catch((error: unknown) => {
        throw new ExcelMergeError(ErrorCodes.inputUnreadable, t('host.error.input', path.basename(uri.fsPath)), { filesChanged: false, nextStep: t('host.error.input.next'), retryable: true, cause: error });
      });
      return descriptorSource(parseDescriptor(text, uri.fsPath, t), t);
    }
    // Opened without the command (for example restored at start-up): read the conflict from git now.
    return GitSource.open(this.env.git(), uri.fsPath, t);
  }

  async openCustomDocument(uri: vscode.Uri, openContext: vscode.CustomDocumentOpenContext): Promise<MergeDocument> {
    const t = translate;
    const source = await this.sourceFor(uri);
    const copies = new TemporaryCopies(path.join(this.storage, 'open-in-excel'), t);
    const document = new MergeDocument(uri, source, draftFile(this.storage, uri.fsPath), copies);
    document.controller = this.createController(document);
    try {
      await vscode.window.withProgress({ location: vscode.ProgressLocation.Notification, title: t('host.progress.load', source.name) }, async () => {
        const controller = document.controller as MergeController;
        await controller.start(await source.read());
        await this.restoreDraft(document, openContext.backupId);
      });
    } catch (error: unknown) {
      document.dispose();
      throw error;
    }
    this.documents.add(document);
    document.onDispose = () => {
      this.documents.delete(document);
    };
    return document;
  }

  private async restoreDraft(document: MergeDocument, backupId: string | undefined): Promise<void> {
    const t = translate;
    const controller = document.controller as MergeController;
    let draft: Draft | undefined;
    try {
      draft = backupId === undefined ? await readDraftFile(document.draftPath, document.source.name, t) : parseDraft(await readFile(vscode.Uri.parse(backupId).fsPath, 'utf8'));
    } catch (error: unknown) {
      this.env.log.warn(`Draft ignored: ${error instanceof ExcelMergeError ? error.code : 'unreadable'}`);
      void vscode.window.showWarningMessage(t('host.error.draft', document.source.name));
      return;
    }
    if (draft === undefined) {
      return;
    }
    const result = await controller.restoreDraft(draft);
    if (result.stale) {
      void vscode.window.showWarningMessage(t('host.draft.stale'));
    } else if (result.restored > 0) {
      vscode.window.setStatusBarMessage(t('host.draft.restored', result.restored), 5000);
    }
  }

  private createController(document: MergeDocument): MergeController {
    const t = translate;
    const env = this.env;
    const deps: ControllerDeps = {
      t,
      strings: localisedStrings,
      createClient: (): ServiceApi => {
        const service = createNodeWorkerService(env.context.asAbsolutePath(path.join('dist', 'worker.js')));
        service.onDidFail((error) => {
          env.log.error(`Worker failed: ${error.code}`);
          document.controller?.markFailed();
          document.post({ type: 'failed', text: error.message });
          void vscode.window.showErrorMessage(`${error.message} ${error.nextStep}`);
        });
        return service;
      },
      readInputs: () => document.source.read(),
      settings,
      setTheme: async (theme) => {
        await vscode.workspace.getConfiguration('sheetWeave').update('theme', theme, vscode.ConfigurationTarget.Global);
      },
      post: (message) => {
        document.post(message);
      },
      confirm: async (message, detail, buttons) => vscode.window.showWarningMessage(message, { modal: true, detail }, ...buttons),
      pickVersion: async (title, choices) => {
        const picked = await vscode.window.showQuickPick(
          choices.map((choice) => ({ label: choice.label, detail: choice.detail, version: choice.version })),
          { title, placeHolder: title },
        );
        return picked?.version;
      },
      progress: (title, run, onCancel) =>
        Promise.resolve(
          vscode.window.withProgress({ location: vscode.ProgressLocation.Notification, title, cancellable: true }, async (_progress, token) => {
            const subscription = token.onCancellationRequested(onCancel);
            try {
              return await run(() => token.isCancellationRequested);
            } finally {
              subscription.dispose();
            }
          }),
        ),
      openCopy: async (fileName, bytes) => {
        const file = await document.copies.write(fileName, bytes);
        if (!(await vscode.env.openExternal(vscode.Uri.file(file)))) {
          throw new ExcelMergeError(ErrorCodes.openCopyFailed, t('host.error.openCopy', fileName), { filesChanged: false, nextStep: t('host.error.openCopy.next') });
        }
        return file;
      },
      target: () => document.source.output,
      backupDir: () => path.join(this.storage, 'backups'),
      beforeAccept: async () => {
        await document.source.verify?.();
      },
      afterAccept: async (target, action, backupPath) => {
        await document.source.finish?.(target, action);
        if (backupPath !== undefined) {
          try {
            await recordBackup(backupPath, target);
          } catch (error: unknown) {
            // The merge is already done; only "restore backup" loses this entry.
            env.log.warn(`Could not record the backup: ${error instanceof Error ? error.name : 'unknown error'}`);
          }
        }
      },
      info: (message) => {
        void vscode.window.showInformationMessage(message);
      },
      status: (message) => {
        vscode.window.setStatusBarMessage(message, 6000);
      },
      onResolutionsChanged: () => {
        this.changed.fire({ document });
      },
    };
    return new MergeController(deps);
  }

  resolveCustomEditor(document: MergeDocument, panel: vscode.WebviewPanel): void {
    const dist = vscode.Uri.joinPath(this.env.context.extensionUri, 'dist', 'webview');
    panel.webview.options = { enableScripts: true, localResourceRoots: [dist] };
    panel.webview.html = this.html(panel.webview, dist);
    document.panels.add(panel);
    const guarded = this.env.boundary.guard({ operation: translate('host.openWindow'), mayModifyFiles: true }, async (raw: unknown) => {
      const message = parseWebviewMessage(raw);
      if (message === undefined) {
        this.env.log.warn('Ignored a message with an unknown shape from the merge window');
        return;
      }
      await document.controller?.handle(message);
    });
    const subscriptions = [
      panel.webview.onDidReceiveMessage(guarded),
      panel.onDidChangeViewState((event) => {
        if (event.webviewPanel.visible) {
          void document.controller?.handle({ type: 'ready' });
        }
      }),
      vscode.workspace.onDidChangeConfiguration((event) => {
        if (event.affectsConfiguration('sheetWeave.theme')) {
          document.post({ type: 'theme', theme: settings().theme });
        }
      }),
    ];
    panel.onDidDispose(() => {
      document.panels.delete(panel);
      for (const subscription of subscriptions) {
        subscription.dispose();
      }
    });
  }

  private html(webview: vscode.Webview, dist: vscode.Uri): string {
    const nonce = randomBytes(16).toString('base64');
    const script = webview.asWebviewUri(vscode.Uri.joinPath(dist, 'main.js'));
    const style = webview.asWebviewUri(vscode.Uri.joinPath(dist, 'main.css'));
    const csp = `default-src 'none'; style-src ${webview.cspSource}; script-src 'nonce-${nonce}'; img-src ${webview.cspSource}; font-src ${webview.cspSource};`;
    return `<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta http-equiv="Content-Security-Policy" content="${csp}">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<link rel="stylesheet" href="${style.toString()}">
<title>SheetWeave</title>
</head>
<body>
<div id="root"></div>
<script nonce="${nonce}" src="${script.toString()}"></script>
</body>
</html>`;
  }

  async saveCustomDocument(document: MergeDocument): Promise<void> {
    const controller = document.controller as MergeController;
    const draft = await controller.exportDraft();
    if (draft.resolutions.length === 0) {
      await deleteDraftFile(document.draftPath);
    } else {
      await writeDraftFile(document.draftPath, draft, document.source.name, translate);
    }
    vscode.window.setStatusBarMessage(translate('host.draft.saved'), 5000);
  }

  async saveCustomDocumentAs(document: MergeDocument, destination: vscode.Uri): Promise<void> {
    const draft = await (document.controller as MergeController).exportDraft();
    await writeFile(destination.fsPath, serialiseDraft(draft), 'utf8');
  }

  async revertCustomDocument(document: MergeDocument): Promise<void> {
    const controller = document.controller as MergeController;
    try {
      await controller.start(await document.source.read());
      const draft = await readDraftFile(document.draftPath, document.source.name, translate);
      if (draft !== undefined) {
        await controller.restoreDraft(draft);
      }
    } catch (error: unknown) {
      // Discarding changes on close reverts and then disposes the document; the window is gone, so there is nothing to restore.
      if (document.isDisposed()) {
        return;
      }
      throw error;
    }
    document.post({ type: 'snapshot', snapshot: controller.current as NonNullable<typeof controller.current> });
  }

  async backupCustomDocument(document: MergeDocument, context: vscode.CustomDocumentBackupContext): Promise<vscode.CustomDocumentBackup> {
    const none: vscode.CustomDocumentBackup = { id: context.destination.toString(), delete: () => undefined };
    if (document.isDisposed()) {
      return none;
    }
    let draft: Draft;
    try {
      draft = await (document.controller as MergeController).exportDraft();
    } catch (error: unknown) {
      // The window closed while the backup was being made; there is nothing left to back up.
      if (document.isDisposed()) {
        return none;
      }
      throw error;
    }
    // VS Code hands over a path in the extension's storage folder, which may not exist yet.
    await mkdir(path.dirname(context.destination.fsPath), { recursive: true });
    await writeFile(context.destination.fsPath, serialiseDraft(draft), 'utf8');
    return {
      id: context.destination.toString(),
      delete: () => {
        rmSync(context.destination.fsPath, { force: true });
      },
    };
  }

  dispose(): void {
    for (const document of this.documents) {
      document.dispose();
    }
    this.documents.clear();
    this.changed.dispose();
  }
}
