import type { ActionPreview } from '../engine';
import { ErrorCodes, ExcelMergeError } from '../shared/errors';
import type { ActionId, ConflictView, HostMessage, MenuScope, Notice, Snapshot, ThemeSetting, WebviewMessage } from '../shared/messages';
import type { Translate } from '../shared/strings';
import type { Draft, DraftResult, MergeInputs, MergeOptions, OpenVersion } from './mergeService';
import type { ServiceApi } from './rpc';

/**
 * The merge window's behaviour: it turns webview messages into session operations and decides when
 * to ask the user first (production standards, section 1). It has no VS Code import. The editor
 * supplies the dialogs, progress, files and settings through `ControllerDeps`, so every
 * confirmation and cancel path is unit tested with fakes.
 */

export interface ControllerSettings {
  readonly confirmHunkActions: boolean;
  readonly autoMergeOneSided: boolean;
  readonly theme: ThemeSetting;
}

export interface VersionChoice {
  readonly version: OpenVersion;
  readonly label: string;
  readonly detail: string;
}

export interface ControllerDeps {
  readonly t: Translate;
  /** Translated strings the webview needs. */
  readonly strings: () => Record<string, string>;
  createClient(): ServiceApi;
  /** Reads the workbook versions again (from git in phase 5, from the session file for fixtures). */
  readInputs(): Promise<MergeInputs>;
  settings(): ControllerSettings;
  setTheme(theme: ThemeSetting): Promise<void>;
  post(message: HostMessage): void;
  /** Modal confirmation. Resolves to the chosen button, or `undefined` when cancelled. */
  confirm(message: string, detail: string, buttons: readonly string[]): Promise<string | undefined>;
  pickVersion(title: string, choices: readonly VersionChoice[]): Promise<OpenVersion | undefined>;
  progress<T>(title: string, run: (isCancelled: () => boolean) => Promise<T>, onCancel: () => void): Promise<T>;
  /** Writes a read-only copy outside the repository, opens it, and returns where it is. */
  openCopy(fileName: string, bytes: Uint8Array): Promise<string>;
  /** Where Accept Merge writes the workbook, and where its backups go. */
  target(): string;
  backupDir(): string;
  /** Runs just before the file is written (git: checks the conflict is unchanged). Throw to stop. */
  beforeAccept?(): Promise<void>;
  /** Runs after a successful Accept Merge: `git add`, or `git rm` for a deleted file. */
  afterAccept?(target: string, action: 'write' | 'delete', backupPath: string | undefined): Promise<void>;
  info(message: string): void;
  status(message: string): void;
  onResolutionsChanged(): void;
}

export class MergeController {
  private client: ServiceApi;
  private snapshot: Snapshot | undefined;
  private suppressHunkPrompt = false;
  private clientFailed = false;
  private busy = false;

  constructor(private readonly deps: ControllerDeps) {
    this.client = deps.createClient();
  }

  get current(): Snapshot | undefined {
    return this.snapshot;
  }

  get service(): ServiceApi {
    return this.client;
  }

  /** Marks the worker as failed so the next load starts a new one. */
  markFailed(): void {
    this.clientFailed = true;
  }

  dispose(): void {
    this.client.dispose();
  }

  async start(inputs: MergeInputs): Promise<Snapshot> {
    return this.load(inputs);
  }

  /** Applies saved resolutions to the loaded session. Resolutions from other workbook versions are ignored. */
  async restoreDraft(draft: Draft): Promise<DraftResult> {
    const result = await this.guardClient(() => this.client.importDraft(draft));
    this.show(await this.guardClient(() => this.client.snapshot()));
    return result;
  }

  exportDraft(): Promise<Draft> {
    return this.guardClient(() => this.client.exportDraft());
  }

  private async load(inputs: MergeInputs): Promise<Snapshot> {
    if (this.clientFailed) {
      this.client.dispose();
      this.client = this.deps.createClient();
      this.clientFailed = false;
    }
    const settings = this.deps.settings();
    const snapshot = await this.guardClient(() => this.client.load(inputs, { autoMergeOneSided: settings.autoMergeOneSided } satisfies MergeOptions, this.deps.strings()));
    this.snapshot = snapshot;
    return snapshot;
  }

  private async guardClient<T>(run: () => Promise<T>): Promise<T> {
    try {
      return await run();
    } catch (error: unknown) {
      if (error instanceof ExcelMergeError && error.code === ErrorCodes.workerFailed) {
        this.clientFailed = true;
      }
      throw error;
    }
  }

  private show(snapshot: Snapshot): void {
    this.snapshot = snapshot;
    this.deps.post({ type: 'snapshot', snapshot });
  }

  private notice(kind: Notice['kind'], text: string, undo = false): void {
    this.deps.post({ type: 'notice', notice: { kind, text, undo } });
    this.deps.status(text);
  }

  private setBusy(busy: boolean): void {
    this.busy = busy;
    this.deps.post({ type: 'busy', busy });
  }

  private actionLabel(action: ActionId): string {
    return this.deps.t(`action.${action}`);
  }

  private sheetName(conflict: ConflictView | undefined): string {
    const snapshot = this.snapshot;
    return snapshot?.tabs.find((tab) => tab.key === conflict?.sheetKey)?.name ?? this.deps.t('scope.workbookName');
  }

  private previewLines(preview: ActionPreview): string[] {
    const t = this.deps.t;
    const lines = [t('confirm.rows', preview.rowsKept, preview.rowsDiscarded)];
    if (preview.columnsKept + preview.columnsDiscarded > 0) {
      lines.push(t('confirm.columns', preview.columnsKept, preview.columnsDiscarded));
    }
    if (preview.sheetsKept + preview.sheetsDiscarded > 0) {
      lines.push(t('confirm.sheets', preview.sheetsKept, preview.sheetsDiscarded));
    }
    return lines;
  }

  /** Warnings that always need a prompt, whatever the user's settings. */
  private warnings(preview: ActionPreview): string[] {
    const t = this.deps.t;
    const warnings: string[] = [];
    if (preview.duplicatedRows > 0) {
      warnings.push(t('confirm.duplicatedRows', preview.duplicatedRows));
    }
    if (preview.duplicateKeys.length > 0) {
      warnings.push(t('confirm.duplicateKeys', preview.duplicateKeys.length, preview.duplicateKeys.slice(0, 5).join(', ')));
    }
    return warnings;
  }

  async handle(message: WebviewMessage): Promise<void> {
    if (message.type === 'ready') {
      this.deps.post({ type: 'init', strings: this.deps.strings(), theme: this.deps.settings().theme });
      if (this.snapshot !== undefined) {
        this.show(this.snapshot);
      }
      return;
    }
    if (this.snapshot === undefined) {
      return;
    }
    if (this.busy) {
      // A long operation is running; ignore input so two writes can never overlap.
      return;
    }
    await this.guardClient(() => this.dispatch(message));
  }

  private async dispatch(message: WebviewMessage): Promise<void> {
    switch (message.type) {
      case 'resolve':
        return this.resolveOne(message.id, message.action);
      case 'applyScope':
        return this.applyScope(message.scope, message.action);
      case 'revert':
        return this.revertOne(message.id);
      case 'reset':
        return this.resetScope(message.scope);
      case 'undo':
        return this.undoRedo('undo');
      case 'redo':
        return this.undoRedo('redo');
      case 'navigate':
        this.show((await this.client.navigate(message.direction)).snapshot);
        return;
      case 'selectSheet':
        this.show((await this.client.selectSheet(message.key)).snapshot);
        return;
      case 'selectConflict':
        this.show((await this.client.selectConflict(message.id)).snapshot);
        return;
      case 'setShowOnlyChanged':
        this.show((await this.client.setShowOnlyChanged(message.value)).snapshot);
        return;
      case 'toggleFold':
        this.show((await this.client.toggleFold(message.id)).snapshot);
        return;
      case 'openInExcel':
        return this.openInExcel();
      case 'refresh':
        return this.refresh();
      case 'setTheme':
        await this.deps.setTheme(message.theme);
        this.deps.post({ type: 'theme', theme: message.theme });
        return;
      case 'acceptMerge':
        return this.acceptMerge();
      case 'ready':
        return;
    }
  }

  private async resolveOne(id: string, action: ActionId): Promise<void> {
    const t = this.deps.t;
    const snapshot = this.snapshot as Snapshot;
    const conflict = snapshot.conflicts.find((c) => c.id === id);
    if (conflict === undefined) {
      return;
    }
    const preview = await this.client.preview([id], action);
    const warnings = this.warnings(preview);
    const label = this.actionLabel(action);
    const settings = this.deps.settings();
    const mustAsk = warnings.length > 0;
    if (mustAsk || (settings.confirmHunkActions && !this.suppressHunkPrompt)) {
      const detail = [t('confirm.hunk.detail', snapshot.fileName, this.sheetName(conflict), conflict.ordinal, conflict.total), ...this.previewLines(preview), ...warnings, t('confirm.undoable')].join('\n');
      const again = t('confirm.dontAsk', label);
      const choice = await this.deps.confirm(t('confirm.hunk.title', label), detail, mustAsk ? [label] : [label, again]);
      if (choice === undefined) {
        return;
      }
      if (choice === again) {
        this.suppressHunkPrompt = true;
      }
    }
    const outcome = await this.client.resolve(id, action);
    this.show(outcome.snapshot);
    if (outcome.changed > 0) {
      this.deps.onResolutionsChanged();
    }
    this.notice('info', t('notice.resolved', conflict.ordinal, conflict.total, label), outcome.changed > 0);
  }

  private async applyScope(scope: MenuScope, action: ActionId): Promise<void> {
    const t = this.deps.t;
    const snapshot = this.snapshot as Snapshot;
    const preview = await this.client.previewScope(scope, action);
    const label = this.actionLabel(action);
    const scopeName = scope === 'workbook' ? t('scope.workbookName') : (snapshot.tabs.find((tab) => tab.key === snapshot.activeSheet)?.name ?? t('scope.workbookName'));
    if (preview.conflicts === 0) {
      this.notice('info', t('notice.nothingToApply', scopeName));
      return;
    }
    const detail = [t('confirm.apply.detail', snapshot.fileName, scopeName, preview.conflicts), ...this.previewLines(preview), ...this.warnings(preview), t('confirm.undoable')].join('\n');
    const choice = await this.deps.confirm(t('confirm.apply.title', label, preview.conflicts), detail, [label]);
    if (choice === undefined) {
      return;
    }
    const outcome = await this.client.applyScope(scope, action);
    this.show(outcome.snapshot);
    if (outcome.changed > 0) {
      this.deps.onResolutionsChanged();
    }
    this.notice('info', t('notice.applied', label, outcome.changed, preview.rowsKept, preview.rowsDiscarded), outcome.changed > 0);
  }

  private async revertOne(id: string): Promise<void> {
    const outcome = await this.client.revert(id);
    this.show(outcome.snapshot);
    if (outcome.changed > 0) {
      this.deps.onResolutionsChanged();
    }
    const conflict = outcome.snapshot.conflicts.find((c) => c.id === id);
    this.notice('info', this.deps.t('notice.reverted', conflict?.ordinal ?? 0, conflict?.total ?? 0), outcome.changed > 0);
  }

  private async resetScope(scope: MenuScope): Promise<void> {
    const t = this.deps.t;
    const snapshot = this.snapshot as Snapshot;
    const count = await this.client.resolutionsIn(scope);
    const scopeName = scope === 'workbook' ? t('scope.workbookName') : (snapshot.tabs.find((tab) => tab.key === snapshot.activeSheet)?.name ?? t('scope.workbookName'));
    if (count === 0) {
      this.notice('info', t('notice.nothingToReset', scopeName));
      return;
    }
    const choice = await this.deps.confirm(t('confirm.reset.title', scopeName), [t('confirm.reset.detail', snapshot.fileName, scopeName, count), t('confirm.undoable')].join('\n'), [t('button.reset')]);
    if (choice === undefined) {
      return;
    }
    const outcome = await this.client.reset(scope);
    this.show(outcome.snapshot);
    if (outcome.changed > 0) {
      this.deps.onResolutionsChanged();
    }
    this.notice('info', t('notice.reset', outcome.changed, scopeName), outcome.changed > 0);
  }

  private async undoRedo(which: 'undo' | 'redo'): Promise<void> {
    const snapshot = this.snapshot as Snapshot;
    if ((which === 'undo' && !snapshot.canUndo) || (which === 'redo' && !snapshot.canRedo)) {
      return;
    }
    const outcome = await this.client[which]();
    this.show(outcome.snapshot);
    this.deps.onResolutionsChanged();
    this.notice('info', this.deps.t(which === 'undo' ? 'notice.undone' : 'notice.redone'));
  }

  private async openInExcel(): Promise<void> {
    const t = this.deps.t;
    const options = await this.client.openOptions();
    const choices: VersionChoice[] = [];
    if (options.incoming) {
      choices.push({ version: 'incoming', label: t('version.incoming'), detail: t('open.incoming.detail') });
    }
    if (options.current) {
      choices.push({ version: 'current', label: t('version.current'), detail: t('open.current.detail') });
    }
    if (options.result) {
      choices.push({ version: 'result', label: t('version.result'), detail: options.unresolved > 0 ? t('open.result.unresolved', options.unresolved) : t('open.result.detail') });
    }
    const version = await this.deps.pickVersion(t('open.title'), choices);
    if (version === undefined) {
      return;
    }
    this.setBusy(true);
    try {
      const copy = await this.client.openCopy(version);
      const location = await this.deps.openCopy(copy.fileName, copy.bytes);
      this.notice('info', t('notice.opened', location));
      this.deps.info(t('notice.opened', location));
    } finally {
      this.setBusy(false);
    }
  }

  private async refresh(): Promise<void> {
    const t = this.deps.t;
    const snapshot = this.snapshot as Snapshot;
    if (snapshot.resolutions > 0) {
      const choice = await this.deps.confirm(t('confirm.refresh.title'), t('confirm.refresh.detail', snapshot.fileName, snapshot.resolutions), [t('button.refresh')]);
      if (choice === undefined) {
        return;
      }
    }
    this.setBusy(true);
    try {
      const inputs = await this.deps.readInputs();
      const reloaded = await this.load(inputs);
      this.show(reloaded);
      this.deps.onResolutionsChanged();
      this.notice('info', t('notice.refreshed', reloaded.total));
    } finally {
      this.setBusy(false);
    }
  }

  private async acceptMerge(): Promise<void> {
    const t = this.deps.t;
    const snapshot = this.snapshot as Snapshot;
    this.setBusy(true);
    try {
      const summary = await this.client.prepareAccept();
      const lines = summary.sheets.map((s) => t('confirm.accept.sheet', s.name, s.rows, s.conflicts));
      if (summary.file?.kind === 'delete') {
        lines.push(t('confirm.accept.fileDelete'));
      } else if (summary.file?.kind === 'keep') {
        lines.push(t('confirm.accept.fileKeep', t(`side.${summary.file.side}`)));
      }
      if (summary.sheetsAdded.length > 0) {
        lines.push(t('confirm.accept.added', summary.sheetsAdded.join(', ')));
      }
      if (summary.sheetsRemoved.length > 0) {
        lines.push(t('confirm.accept.removed', summary.sheetsRemoved.join(', ')));
      }
      const target = this.deps.target();
      const detail = [t('confirm.accept.detail', snapshot.fileName, target), ...lines, t('confirm.accept.backup'), ...(this.deps.afterAccept === undefined ? [] : [t('confirm.accept.git')])].join('\n');
      const choice = await this.deps.confirm(t('confirm.accept.title', snapshot.fileName), detail, [t('button.acceptMerge')]);
      if (choice === undefined) {
        return;
      }
      await this.deps.beforeAccept?.();
      const result = await this.deps.progress(
        t('progress.accept', snapshot.fileName),
        () => this.client.commitAccept({ target, backupDir: this.deps.backupDir() }),
        () => {
          this.client.cancel();
        },
      );
      await this.deps.afterAccept?.(target, result.action, result.backupPath);
      const backup = result.backupPath === undefined ? t('notice.noBackup') : t('notice.backupAt', result.backupPath);
      const done = result.action === 'delete' ? t('notice.acceptedDelete', snapshot.fileName) : t('notice.accepted', snapshot.fileName, target);
      this.notice('info', done);
      this.deps.info(`${done} ${backup}`);
    } finally {
      this.setBusy(false);
    }
  }

}
