import { ErrorCodes, ExcelMergeError } from '../shared/errors';
import { isCombination, UNRESOLVED, type Action, type ConflictState, type ConflictStates } from './actions';
import { keyText, type Blocker, type Conflict, type RowHunk, type SheetDiff, type WorkbookDiff } from './diff';
import { buildSheetResult, buildWorkbookResult, columnPresent, hunkResultRows, sheetPresence, type ResultRow, type UnresolvedPolicy, type WorkbookResult } from './result';

/**
 * A merge session: the diff plus an immutable log of resolution states. Every operation returns a
 * new session; undo and redo move through the log. Operations that change nothing add no entry.
 */
export interface SessionOptions {
  /** Pre-resolve one-sided conflicts that the base proves the other side did not touch. */
  readonly autoMergeOneSided: boolean;
}

export interface MergeSession {
  readonly diff: WorkbookDiff;
  readonly initial: ConflictStates;
  readonly history: readonly ConflictStates[];
  readonly position: number;
}

export interface SessionChange {
  readonly session: MergeSession;
  /** Conflicts whose state changed. Empty when nothing changed. */
  readonly changed: readonly string[];
}

/** `workbook`, or the key of one sheet. */
export type Scope = 'workbook' | { readonly sheet: string };

export function createSession(diff: WorkbookDiff, options: SessionOptions): MergeSession {
  const initial = new Map<string, ConflictState>();
  for (const conflict of diff.conflicts) {
    if (options.autoMergeOneSided && conflict.autoMergeable) {
      initial.set(conflict.id, { status: 'auto-merged', action: conflict.kind === 'incoming-only' ? 'incoming' : 'current' });
    } else {
      initial.set(conflict.id, UNRESOLVED);
    }
  }
  return { diff, initial, history: [initial], position: 0 };
}

export function statesOf(session: MergeSession): ConflictStates {
  return session.history[session.position] as ConflictStates;
}

export function conflictById(session: MergeSession, id: string): Conflict {
  const conflict = session.diff.conflicts.find((c) => c.id === id);
  if (conflict === undefined) {
    throw new ExcelMergeError(ErrorCodes.unknownConflict, 'The conflict no longer exists in this merge session.', {
      filesChanged: false,
      nextStep: 'Refresh the merge window and try again.',
    });
  }
  return conflict;
}

export function stateOf(session: MergeSession, id: string): ConflictState {
  conflictById(session, id);
  return statesOf(session).get(id) ?? UNRESOLVED;
}

export function conflictsIn(session: MergeSession, scope: Scope): readonly Conflict[] {
  return scope === 'workbook' ? session.diff.conflicts : session.diff.conflicts.filter((c) => c.sheetKey === scope.sheet);
}

export function unresolvedIn(session: MergeSession, scope: Scope): readonly Conflict[] {
  const states = statesOf(session);
  return conflictsIn(session, scope).filter((c) => (states.get(c.id) ?? UNRESOLVED).status === 'unresolved');
}

function commit(session: MergeSession, update: (next: Map<string, ConflictState>) => void): SessionChange {
  const before = statesOf(session);
  const next = new Map(before);
  update(next);
  const changed = [...next.keys()].filter((id) => !sameState(before.get(id), next.get(id)));
  if (changed.length === 0) {
    return { session, changed };
  }
  const history = [...session.history.slice(0, session.position + 1), next];
  return { session: { ...session, history, position: history.length - 1 }, changed };
}

function sameState(a: ConflictState | undefined, b: ConflictState | undefined): boolean {
  const x = a ?? UNRESOLVED;
  const y = b ?? UNRESOLVED;
  return x.status === y.status && (x.status === 'unresolved' || x.action === (y as { action: Action }).action);
}

/** Resolves the given conflicts with `action`, whatever their state. */
export function resolve(session: MergeSession, ids: readonly string[], action: Action): SessionChange {
  ids.forEach((id) => conflictById(session, id));
  return commit(session, (next) => {
    for (const id of ids) {
      next.set(id, { status: 'resolved', action });
    }
  });
}

/** Apply to sheet / Apply to workbook: resolves only the unresolved conflicts in scope. */
export function applyToScope(session: MergeSession, scope: Scope, action: Action): SessionChange {
  return resolve(
    session,
    unresolvedIn(session, scope).map((c) => c.id),
    action,
  );
}

/** Makes resolved or auto-merged conflicts unresolved again. */
export function revert(session: MergeSession, ids: readonly string[]): SessionChange {
  ids.forEach((id) => conflictById(session, id));
  return commit(session, (next) => {
    for (const id of ids) {
      next.set(id, UNRESOLVED);
    }
  });
}

/** Restores the initial state (including auto-merges) of every conflict in scope. */
export function reset(session: MergeSession, scope: Scope): SessionChange {
  return commit(session, (next) => {
    for (const conflict of conflictsIn(session, scope)) {
      next.set(conflict.id, session.initial.get(conflict.id) ?? UNRESOLVED);
    }
  });
}

export function canUndo(session: MergeSession): boolean {
  return session.position > 0;
}

export function canRedo(session: MergeSession): boolean {
  return session.position < session.history.length - 1;
}

export function undo(session: MergeSession): MergeSession {
  return canUndo(session) ? { ...session, position: session.position - 1 } : session;
}

export function redo(session: MergeSession): MergeSession {
  return canRedo(session) ? { ...session, position: session.position + 1 } : session;
}

export function unresolvedCount(session: MergeSession, scope: Scope = 'workbook'): number {
  return unresolvedIn(session, scope).length;
}

export interface AcceptMergeCheck {
  readonly ok: boolean;
  readonly unresolved: number;
  readonly blockers: readonly Blocker[];
}

/** Accept Merge is allowed only with no unresolved conflict and nothing blocking the result. */
export function acceptMergeCheck(session: MergeSession): AcceptMergeCheck {
  const unresolved = unresolvedCount(session);
  const result = buildWorkbookResult(session.diff, statesOf(session), 'current');
  const blockers = [...session.diff.blockers, ...(result.kind === 'merge' ? result.problems : [])];
  return { ok: unresolved === 0 && blockers.length === 0, unresolved, blockers };
}

export function buildResult(session: MergeSession, policy: UnresolvedPolicy): WorkbookResult {
  return buildWorkbookResult(session.diff, statesOf(session), policy);
}

/**
 * The conflict after (or before) `fromId`, across sheets, wrapping at the ends. With
 * `unresolvedOnly` it skips resolved and auto-merged conflicts. Returns `undefined` when there is none.
 */
export function adjacentConflict(session: MergeSession, fromId: string | undefined, direction: 'next' | 'previous', unresolvedOnly = false): string | undefined {
  const all = session.diff.conflicts;
  const states = statesOf(session);
  const eligible = (c: Conflict): boolean => !unresolvedOnly || (states.get(c.id) ?? UNRESOLVED).status === 'unresolved';
  const start = fromId === undefined ? -1 : all.findIndex((c) => c.id === fromId);
  if (fromId !== undefined && start < 0) {
    conflictById(session, fromId);
  }
  const step = direction === 'next' ? 1 : -1;
  const n = all.length;
  const origin = start < 0 ? (direction === 'next' ? -1 : n) : start;
  for (let k = 1; k <= n; k++) {
    const candidate = all[(((origin + step * k) % n) + n) % n] as Conflict;
    if (eligible(candidate) && (candidate.id !== fromId || k === n)) {
      return candidate.id;
    }
  }
  return undefined;
}

export interface ActionPreview {
  /** Conflicts whose state would change. */
  readonly conflicts: number;
  readonly rowsKept: number;
  readonly rowsDiscarded: number;
  /** Base rows Accept Combination would keep in two versions (the duplicate warning). */
  readonly duplicatedRows: number;
  /** Key values that would occur more than once in the key column. */
  readonly duplicateKeys: readonly string[];
  readonly columnsKept: number;
  readonly columnsDiscarded: number;
  readonly sheetsKept: number;
  readonly sheetsDiscarded: number;
}

/** What resolving `ids` with `action` would do, for confirmations and summaries. Changes nothing. */
export function previewResolution(session: MergeSession, ids: readonly string[], action: Action): ActionPreview {
  const conflicts = ids.map((id) => conflictById(session, id));
  const states = statesOf(session);
  let changed = 0;
  let rowsKept = 0;
  let rowsDiscarded = 0;
  let duplicatedRows = 0;
  let columnsKept = 0;
  let columnsDiscarded = 0;
  let sheetsKept = 0;
  let sheetsDiscarded = 0;
  const sheetOf = (key: string | undefined): SheetDiff | undefined => session.diff.sheets.find((s) => s.key === key);
  const affectedSheets = new Map<string, RowHunk[]>();
  for (const conflict of conflicts) {
    if (!sameAction(states.get(conflict.id), action)) {
      changed++;
    }
    const sheet = sheetOf(conflict.sheetKey);
    if (conflict.scope === 'rows' && sheet !== undefined) {
      const kept = hunkResultRows(sheet, conflict, action).length;
      const candidates = conflict.currentRows.length + conflict.incomingRows.length - conflict.sameOnBoth.length;
      rowsKept += kept;
      rowsDiscarded += Math.max(0, candidates - kept);
      if (isCombination(action)) {
        duplicatedRows += conflict.duplicatedRows;
      }
      affectedSheets.set(sheet.key, [...(affectedSheets.get(sheet.key) ?? []), conflict]);
    } else if (conflict.scope === 'column' && sheet !== undefined) {
      if (columnPresent(sheet, conflict, action)) {
        columnsKept++;
      } else {
        columnsDiscarded++;
      }
    } else if (conflict.scope === 'sheet' && sheet !== undefined) {
      if (sheetPresence(sheet, action).present) {
        sheetsKept++;
      } else {
        sheetsDiscarded++;
      }
    }
  }

  const duplicateKeys = new Set<string>();
  const hypothetical = new Map(states);
  for (const id of ids) {
    hypothetical.set(id, { status: 'resolved', action });
  }
  for (const [key, hunks] of affectedSheets) {
    const sheet = sheetOf(key) as SheetDiff;
    if (sheet.keyColumn === undefined) {
      continue;
    }
    const result = buildSheetResult(sheet, hypothetical, 'placeholder');
    const affected = new Set(hunks.map((h) => h.id));
    const counts = new Map<string, { count: number; affected: boolean }>();
    for (const row of result?.rows ?? []) {
      if (row.kind === 'placeholder') {
        continue;
      }
      const text = keyOf(sheet, row);
      if (text === '') {
        continue;
      }
      const entry = counts.get(text) ?? { count: 0, affected: false };
      entry.count++;
      entry.affected ||= row.conflictId !== undefined && affected.has(row.conflictId);
      counts.set(text, entry);
    }
    for (const [text, entry] of counts) {
      if (entry.count > 1 && entry.affected) {
        duplicateKeys.add(text);
      }
    }
  }
  return {
    conflicts: changed,
    rowsKept,
    rowsDiscarded,
    duplicatedRows,
    duplicateKeys: [...duplicateKeys].sort(),
    columnsKept,
    columnsDiscarded,
    sheetsKept,
    sheetsDiscarded,
  };
}

function keyOf(sheet: SheetDiff, row: ResultRow): string {
  const index = row[row.from];
  return index === undefined ? '' : keyText(sheet, row.from, index);
}

function sameAction(state: ConflictState | undefined, action: Action): boolean {
  return state !== undefined && state.status === 'resolved' && state.action === action;
}
