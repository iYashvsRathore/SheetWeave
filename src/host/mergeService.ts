import * as path from 'node:path';
import {
  acceptMergeCheck,
  adjacentConflict,
  applyToScope,
  conflictById,
  createSession,
  diffWorkbook,
  previewResolution,
  redo,
  reset,
  resolve,
  revert,
  stateOf,
  undo,
  unresolvedIn,
  buildResult,
  type Action,
  type ActionPreview,
  type MergeSession,
  type Scope,
  type Side,
  type WorkbookModel,
} from '../engine';
import {
  nodeFs,
  readWorkbook,
  saveWorkbook,
  sha256,
  validateWorkbook,
  writeMergedWorkbook,
  type ExpectedSheet,
  type SaveFs,
  type SourceWorkbook,
  type WriteBlocker,
} from '../ooxml';
import { ErrorCodes, ExcelMergeError } from '../shared/errors';
import { ACTION_IDS, type ActionId, type MenuScope, type Snapshot } from '../shared/messages';
import { makeTranslate, type Translate } from '../shared/strings';
import { buildSnapshot, type ViewState } from './viewModel';

/**
 * The merge window's session: reads the three workbook versions, runs the diff, keeps the
 * resolutions and the view state, and writes Open in Excel copies and the merged workbook. It has
 * no VS Code import, so it runs in the worker thread and is unit tested directly.
 */

export interface MergeInputs {
  /** File name shown in the title bar, for example `sales-report.xlsx`. */
  readonly fileName: string;
  readonly incomingRef: string;
  readonly currentRef: string;
  readonly base?: Uint8Array | undefined;
  readonly current?: Uint8Array | undefined;
  readonly incoming?: Uint8Array | undefined;
  /** SHA-256 of the file Accept Merge will replace, or `undefined` when it does not exist yet. */
  readonly targetHash?: string | undefined;
}

export interface MergeOptions {
  readonly autoMergeOneSided: boolean;
  readonly keyColumns?: Readonly<Record<string, string>> | undefined;
}

export interface Outcome {
  /** Conflicts whose state changed. */
  readonly changed: number;
  readonly snapshot: Snapshot;
}

export interface Draft {
  readonly version: 1;
  readonly fingerprint: string;
  /** Conflicts whose state differs from the initial one; `null` returns an auto-merged one to unresolved. */
  readonly resolutions: readonly { readonly id: string; readonly action: ActionId | null }[];
}

export interface DraftResult {
  readonly restored: number;
  /** The draft belongs to different workbook versions and was ignored. */
  readonly stale: boolean;
}

export type OpenVersion = 'incoming' | 'current' | 'result';

export interface OpenOptions {
  readonly incoming: boolean;
  readonly current: boolean;
  readonly result: boolean;
  /** Unresolved conflicts that keep the current rows in a result preview. */
  readonly unresolved: number;
}

export interface OpenCopy {
  readonly bytes: Uint8Array;
  readonly fileName: string;
  readonly unresolved: number;
}

export interface AcceptSummary {
  /** Set when the resolution keeps or deletes the whole file (modify/delete) instead of writing a merged workbook. */
  readonly file?: { readonly kind: 'delete' } | { readonly kind: 'keep'; readonly side: Side };
  readonly sheets: readonly { readonly name: string; readonly rows: number; readonly conflicts: number }[];
  readonly sheetsAdded: readonly string[];
  readonly sheetsRemoved: readonly string[];
}

export interface AcceptOptions {
  readonly target: string;
  readonly backupDir: string;
  readonly fs?: SaveFs | undefined;
}

export interface AcceptResult {
  readonly backupPath: string | undefined;
  /** `delete`: the existing file was backed up and the caller must delete it (git rm). */
  readonly action: 'write' | 'delete';
}

export function describeBlockers(blockers: readonly WriteBlocker[], t: Translate): string {
  const shown = blockers.slice(0, 5).map((b) => {
    const where = [b.sheet, b.cell ?? b.part ?? b.name ?? b.change].filter((x): x is string => x !== undefined && x !== '').join(' ');
    return where === '' ? b.code : `${b.code} (${where})`;
  });
  const more = blockers.length > shown.length ? ` ${t('blocked.more', blockers.length - shown.length)}` : '';
  return `${shown.join('; ')}${more}`;
}

function fingerprintOf(inputs: MergeInputs): string {
  const part = (bytes: Uint8Array | undefined): string => (bytes === undefined ? '-' : sha256(bytes));
  return sha256(new TextEncoder().encode(`${part(inputs.base)}|${part(inputs.current)}|${part(inputs.incoming)}`));
}

function toAction(id: ActionId): Action {
  return id;
}

export class MergeService {
  private session: MergeSession;
  private view: ViewState;
  private readonly sources: { base: SourceWorkbook | undefined; current: SourceWorkbook | undefined; incoming: SourceWorkbook | undefined };
  private readonly fingerprint: string;
  private prepared: { bytes: Uint8Array | undefined; expected: readonly ExpectedSheet[]; summary: AcceptSummary; keep: boolean } | undefined;
  private cancelled = false;
  private targetHash: string | undefined;
  private readonly t: Translate;

  constructor(
    private readonly inputs: MergeInputs,
    options: MergeOptions,
    strings: Readonly<Record<string, string>> = {},
  ) {
    this.t = makeTranslate(strings);
    this.targetHash = inputs.targetHash;
    const read = (bytes: Uint8Array | undefined): SourceWorkbook | undefined => (bytes === undefined ? undefined : readWorkbook(bytes));
    this.sources = { base: read(inputs.base), current: read(inputs.current), incoming: read(inputs.incoming) };
    const model = (source: SourceWorkbook | undefined): WorkbookModel | undefined => source?.model;
    const diff = diffWorkbook(model(this.sources.base), model(this.sources.current), model(this.sources.incoming), options.keyColumns === undefined ? {} : { keyColumns: options.keyColumns });
    this.session = createSession(diff, { autoMergeOneSided: options.autoMergeOneSided });
    this.fingerprint = fingerprintOf(inputs);
    const first = diff.conflicts.find((c) => stateOf(this.session, c.id).status === 'unresolved') ?? diff.conflicts[0];
    this.view = { activeSheet: first?.sheetKey ?? diff.sheets[0]?.key, selectedConflictId: first?.id, showOnlyChanged: true, expanded: new Set() };
  }

  snapshot(): Snapshot {
    return buildSnapshot({ session: this.session, fileName: this.inputs.fileName, incomingRef: this.inputs.incomingRef, currentRef: this.inputs.currentRef, view: this.view, t: this.t });
  }

  private outcome(changed: number): Outcome {
    this.prepared = undefined;
    return { changed, snapshot: this.snapshot() };
  }

  private scopeOf(scope: MenuScope): Scope {
    if (scope === 'workbook') {
      return 'workbook';
    }
    const key = this.view.activeSheet;
    if (key === undefined) {
      return 'workbook';
    }
    return { sheet: key };
  }

  /** Ids of the unresolved conflicts a scope action would change. */
  scopeIds(scope: MenuScope): string[] {
    return unresolvedIn(this.session, this.scopeOf(scope)).map((c) => c.id);
  }

  preview(ids: readonly string[], action: ActionId): ActionPreview {
    return previewResolution(this.session, ids, toAction(action));
  }

  previewScope(scope: MenuScope, action: ActionId): ActionPreview {
    return this.preview(this.scopeIds(scope), action);
  }

  private select(id: string | undefined): void {
    const conflict = id === undefined ? undefined : this.session.diff.conflicts.find((c) => c.id === id);
    this.view = { ...this.view, selectedConflictId: id, activeSheet: conflict?.sheetKey ?? this.view.activeSheet };
  }

  private selectNextUnresolved(from: string | undefined): void {
    const next = adjacentConflict(this.session, from, 'next', true);
    if (next !== undefined) {
      this.select(next);
    }
  }

  resolve(id: string, action: ActionId): Outcome {
    const change = resolve(this.session, [id], toAction(action));
    this.session = change.session;
    this.selectNextUnresolved(id);
    return this.outcome(change.changed.length);
  }

  applyScope(scope: MenuScope, action: ActionId): Outcome {
    const change = applyToScope(this.session, this.scopeOf(scope), toAction(action));
    this.session = change.session;
    this.selectNextUnresolved(this.view.selectedConflictId);
    return this.outcome(change.changed.length);
  }

  revert(id: string): Outcome {
    const change = revert(this.session, [id]);
    this.session = change.session;
    this.select(id);
    return this.outcome(change.changed.length);
  }

  reset(scope: MenuScope): Outcome {
    const change = reset(this.session, this.scopeOf(scope));
    this.session = change.session;
    return this.outcome(change.changed.length);
  }

  /** Number of resolved or auto-merged conflicts in a scope, for the Reset confirmation. */
  resolutionsIn(scope: MenuScope): number {
    const target = this.scopeOf(scope);
    const sheetKey = typeof target === 'object' ? target.sheet : undefined;
    return this.session.diff.conflicts.filter((c) => (sheetKey === undefined || c.sheetKey === sheetKey) && stateOf(this.session, c.id).status !== 'unresolved').length;
  }

  undo(): Outcome {
    this.session = undo(this.session);
    return this.outcome(1);
  }

  redo(): Outcome {
    this.session = redo(this.session);
    return this.outcome(1);
  }

  navigate(direction: 'next' | 'previous'): Outcome {
    const next = adjacentConflict(this.session, this.view.selectedConflictId, direction);
    if (next !== undefined) {
      this.select(next);
    }
    return this.outcome(0);
  }

  selectSheet(key: string): Outcome {
    if (this.session.diff.sheets.some((s) => s.key === key)) {
      const own = this.session.diff.conflicts.filter((c) => c.sheetKey === key);
      const first = own.find((c) => stateOf(this.session, c.id).status === 'unresolved') ?? own[0];
      this.view = { ...this.view, activeSheet: key, selectedConflictId: first?.id };
    }
    return this.outcome(0);
  }

  selectConflict(id: string): Outcome {
    conflictById(this.session, id);
    this.select(id);
    return this.outcome(0);
  }

  setShowOnlyChanged(value: boolean): Outcome {
    this.view = { ...this.view, showOnlyChanged: value, expanded: new Set() };
    return this.outcome(0);
  }

  toggleFold(id: string): Outcome {
    const expanded = new Set(this.view.expanded);
    if (expanded.has(id)) {
      expanded.delete(id);
    } else {
      expanded.add(id);
    }
    this.view = { ...this.view, expanded };
    return this.outcome(0);
  }

  exportDraft(): Draft {
    const initial = this.session.initial;
    const resolutions: { id: string; action: ActionId | null }[] = [];
    for (const conflict of this.session.diff.conflicts) {
      const state = stateOf(this.session, conflict.id);
      const before = initial.get(conflict.id);
      if (state.status === 'unresolved') {
        if (before !== undefined && before.status !== 'unresolved') {
          resolutions.push({ id: conflict.id, action: null });
        }
      } else if (state.status === 'resolved') {
        resolutions.push({ id: conflict.id, action: state.action });
      }
    }
    return { version: 1, fingerprint: this.fingerprint, resolutions };
  }

  importDraft(draft: Draft): DraftResult {
    if (draft.fingerprint !== this.fingerprint) {
      return { restored: 0, stale: true };
    }
    const known = new Set(this.session.diff.conflicts.map((c) => c.id));
    let restored = 0;
    for (const { id, action } of draft.resolutions) {
      if (!known.has(id) || (action !== null && !ACTION_IDS.includes(action))) {
        continue;
      }
      const change = action === null ? revert(this.session, [id]) : resolve(this.session, [id], toAction(action));
      this.session = change.session;
      restored += change.changed.length;
    }
    this.prepared = undefined;
    return { restored, stale: false };
  }

  openOptions(): OpenOptions {
    const mergeable = this.sources.current !== undefined && this.sources.incoming !== undefined;
    return {
      incoming: this.sources.incoming !== undefined,
      current: this.sources.current !== undefined,
      result: mergeable,
      unresolved: unresolvedIn(this.session, 'workbook').length,
    };
  }

  openCopy(version: OpenVersion): OpenCopy {
    const extension = path.extname(this.inputs.fileName);
    const stem = path.basename(this.inputs.fileName, extension);
    const unresolved = unresolvedIn(this.session, 'workbook').length;
    const unavailable = (): never => {
      throw new ExcelMergeError(ErrorCodes.mergeBlocked, this.t('error.noVersion', this.t(`version.${version}`)), {
        filesChanged: false,
        nextStep: this.t('error.noVersion.next'),
      });
    };
    if (version === 'result') {
      const { current, incoming } = this.sources;
      if (current === undefined || incoming === undefined) {
        return unavailable();
      }
      const written = writeMergedWorkbook({ base: this.sources.base, current, incoming }, this.session, 'preview');
      if (!written.ok) {
        throw new ExcelMergeError(ErrorCodes.mergeBlocked, this.t('error.previewBlocked', describeBlockers(written.blockers, this.t)), {
          filesChanged: false,
          nextStep: this.t('error.previewBlocked.next'),
        });
      }
      return { bytes: written.bytes, fileName: `${stem}-result-preview${extension}`, unresolved };
    }
    const bytes = this.inputs[version];
    if (bytes === undefined) {
      return unavailable();
    }
    return { bytes, fileName: `${stem}-${version}${extension}`, unresolved };
  }

  /** Writes the merged workbook in memory and reports what it contains. Blockers throw before any prompt. */
  prepareAccept(): AcceptSummary {
    const check = acceptMergeCheck(this.session);
    if (!check.ok) {
      throw new ExcelMergeError(ErrorCodes.mergeBlocked, check.unresolved > 0 ? this.t('error.unresolved', check.unresolved) : this.t('error.engineBlocked', check.blockers.map((b) => b.code).join(', ')), {
        filesChanged: false,
        nextStep: check.unresolved > 0 ? this.t('error.unresolved.next') : this.t('error.engineBlocked.next'),
      });
    }
    const decided = buildResult(this.session, 'placeholder');
    if (decided.kind === 'delete') {
      const summary: AcceptSummary = { file: { kind: 'delete' }, sheets: [], sheetsAdded: [], sheetsRemoved: [] };
      this.prepared = { bytes: undefined, expected: [], summary, keep: false };
      return summary;
    }
    if (decided.kind === 'keep') {
      const bytes = this.inputs[decided.side];
      if (bytes === undefined) {
        throw new ExcelMergeError(ErrorCodes.mergeBlocked, this.t('error.noVersion', this.t(`version.${decided.side}`)), { filesChanged: false, nextStep: this.t('error.noVersion.next') });
      }
      const summary: AcceptSummary = { file: { kind: 'keep', side: decided.side }, sheets: [], sheetsAdded: [], sheetsRemoved: [] };
      this.prepared = { bytes, expected: [], summary, keep: true };
      return summary;
    }
    const { current, incoming } = this.sources;
    if (current === undefined || incoming === undefined) {
      throw new ExcelMergeError(ErrorCodes.mergeBlocked, this.t('error.fileLevel'), { filesChanged: false, nextStep: this.t('error.fileLevel.next') });
    }
    const written = writeMergedWorkbook({ base: this.sources.base, current, incoming }, this.session, 'final');
    if (!written.ok) {
      throw new ExcelMergeError(ErrorCodes.mergeBlocked, this.t('error.blocked', describeBlockers(written.blockers, this.t)), {
        filesChanged: false,
        nextStep: this.t('error.blocked.next'),
      });
    }
    const sheets = decided.sheets.map((s) => ({ name: s.name, rows: s.rows.length, conflicts: this.session.diff.conflicts.filter((c) => c.sheetKey === s.key).length }));
    const summary: AcceptSummary = { sheets, sheetsAdded: written.summary.sheetsAdded, sheetsRemoved: written.summary.sheetsRemoved };
    this.prepared = { bytes: written.bytes, expected: written.expected, summary, keep: false };
    return summary;
  }

  cancel(): void {
    this.cancelled = true;
  }

  /** Saves what `prepareAccept` wrote: backup, temporary file, validation, rename. A delete only backs up. */
  async commitAccept(options: AcceptOptions): Promise<AcceptResult> {
    const prepared = this.prepared;
    if (prepared === undefined) {
      throw new ExcelMergeError(ErrorCodes.mergeBlocked, this.t('error.notPrepared'), { filesChanged: false, nextStep: this.t('error.notPrepared.next') });
    }
    this.cancelled = false;
    if (prepared.bytes === undefined) {
      return { backupPath: await this.backUp(options), action: 'delete' };
    }
    const result = await saveWorkbook({
      target: options.target,
      bytes: prepared.bytes,
      backupDir: options.backupDir,
      expectedHash: this.targetHash,
      validate: (bytes) => {
        if (prepared.keep) {
          // A kept version is written as it is; it only has to be a readable workbook.
          readWorkbook(bytes);
          return [];
        }
        return validateWorkbook(bytes, prepared.expected);
      },
      isCancelled: () => this.cancelled,
      ...(options.fs === undefined ? {} : { fs: options.fs }),
    });
    // A later Accept Merge in the same session must expect the file this one wrote.
    this.targetHash = sha256(prepared.bytes);
    return { backupPath: result.backupPath, action: 'write' };
  }

  /** Copies the file that is about to be deleted to the backup folder. Returns where, or `undefined` when there is no file. */
  private async backUp(options: AcceptOptions): Promise<string | undefined> {
    const fs = options.fs ?? nodeFs;
    let original: Uint8Array;
    try {
      original = await fs.readFile(options.target);
    } catch (error: unknown) {
      if (error instanceof Error && 'code' in error && error.code === 'ENOENT') {
        return undefined;
      }
      throw new ExcelMergeError(ErrorCodes.fileReadOnly, this.t('error.backupRead', path.basename(options.target)), { filesChanged: false, nextStep: this.t('error.backupRead.next'), retryable: true, cause: error });
    }
    if (sha256(original) !== this.targetHash) {
      throw new ExcelMergeError(ErrorCodes.fileChanged, this.t('error.changedOnDisk', path.basename(options.target)), { filesChanged: false, nextStep: this.t('error.changedOnDisk.next') });
    }
    const backup = path.join(options.backupDir, `${new Date().toISOString().replace(/[:.]/g, '-')}-${path.basename(options.target)}`);
    try {
      await fs.mkdir(options.backupDir, { recursive: true });
      await fs.copyFile(options.target, backup);
    } catch (error: unknown) {
      throw new ExcelMergeError(ErrorCodes.saveFailed, this.t('error.backupWrite', path.basename(options.target)), { filesChanged: false, nextStep: this.t('error.backupWrite.next'), retryable: true, cause: error });
    }
    return backup;
  }
}
