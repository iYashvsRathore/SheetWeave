import {
  buildResult,
  columnLetters,
  displayText,
  canRedo,
  canUndo,
  hunkHeight,
  stateOf,
  statesOf,
  unresolvedCount,
  unresolvedIn,
  type Cell,
  type Conflict,
  type MergeSession,
  type RowHunk,
  type Side,
  type SheetDiff,
  type SheetResult,
  type UnifiedColumn,
} from '../engine';
import type {
  ApplyCounts,
  CellView,
  ConflictView,
  GridLine,
  PaneColumn,
  PaneRow,
  PaneRowStatus,
  ResultLine,
  SheetView,
  Snapshot,
  TabView,
} from '../shared/messages';
import type { Translate } from '../shared/strings';

/**
 * Builds the view model the webview renders from a merge session. Pure: no VS Code, file system or
 * thread access, so it is unit tested directly and runs in the worker.
 */

export interface ViewState {
  readonly activeSheet: string | undefined;
  readonly selectedConflictId: string | undefined;
  readonly showOnlyChanged: boolean;
  /** Fold ids the user expanded. */
  readonly expanded: ReadonlySet<string>;
}

export interface SnapshotInput {
  readonly session: MergeSession;
  readonly fileName: string;
  readonly incomingRef: string;
  readonly currentRef: string;
  readonly view: ViewState;
  readonly t: Translate;
}

export function cellText(cell: Cell | null | undefined): string {
  if (cell === null || cell === undefined) {
    return '';
  }
  return cell.formula === undefined ? displayText(cell) : `=${cell.formula}`;
}

function cellView(cell: Cell | null | undefined, marker?: '+' | '~'): CellView {
  const numeric = cell?.formula === undefined && cell?.value.type === 'number';
  const view: { t: string; m?: '+' | '~'; num?: true } = { t: cellText(cell) };
  if (marker !== undefined) {
    view.m = marker;
  }
  if (numeric) {
    view.num = true;
  }
  return view;
}

function paneColumns(sheet: SheetDiff, side: Side): { readonly unified: readonly UnifiedColumn[]; readonly view: readonly PaneColumn[] } {
  const unified = sheet.columns.filter((c) => c[side] !== undefined).sort((a, b) => (a[side] as number) - (b[side] as number));
  return { unified, view: unified.map((c) => ({ letter: columnLetters(c[side] as number), header: c.header })) };
}

function paneRow(sheet: SheetDiff, side: Side, columns: readonly UnifiedColumn[], rowIndex: number, status: PaneRowStatus, changed: ReadonlySet<number>): PaneRow {
  const row = sheet.rows[side]?.[rowIndex];
  const cells = columns.map((column) => {
    const cell = row?.[column[side] as number];
    const marker = status === 'added' && cellText(cell) !== '' ? '+' : status === 'modified' && changed.has(column.index) ? '~' : undefined;
    return cellView(cell, marker);
  });
  return { n: rowIndex + 1, status, cells };
}

function hunkPaneRow(sheet: SheetDiff, hunk: RowHunk, side: Side, columns: readonly UnifiedColumn[], offset: number): PaneRow | null {
  const info = (side === 'incoming' ? hunk.incomingRows : hunk.currentRows)[offset];
  if (info === undefined) {
    return null;
  }
  const status: PaneRowStatus = info.sameOnBoth ? 'same' : info.status;
  return paneRow(sheet, side, columns, info.row, status, new Set(info.changedColumns));
}

function conflictView(session: MergeSession, conflict: Conflict, t: Translate): ConflictView {
  const state = stateOf(session, conflict.id);
  let description = '';
  switch (conflict.scope) {
    case 'file':
      description = t('describe.file', conflict.deletedBy === 'current' ? t('side.current') : t('side.incoming'));
      break;
    case 'sheet':
      description = t('describe.sheet', t(`change.${conflict.current}`), t(`change.${conflict.incoming}`));
      break;
    case 'column':
      description = t('describe.column', conflict.header === '' ? columnLetters(conflict.column) : conflict.header, t(`change.${conflict.current}`), t(`change.${conflict.incoming}`));
      break;
    case 'rows':
      break;
  }
  return {
    id: conflict.id,
    scope: conflict.scope,
    kind: conflict.kind,
    sheetKey: conflict.sheetKey,
    ordinal: conflict.ordinal,
    total: conflict.total,
    status: state.status,
    action: state.status === 'unresolved' ? undefined : state.action,
    description,
    duplicatedRows: conflict.scope === 'rows' ? conflict.duplicatedRows : 0,
  };
}

function sheetLines(sheet: SheetDiff, view: ViewState, incoming: readonly UnifiedColumn[], current: readonly UnifiedColumn[]): GridLine[] {
  const lines: GridLine[] = [];
  const hunks = new Map(sheet.hunks.map((h) => [h.id, h]));
  const pushUnchanged = (id: string, incomingStart: number, currentStart: number, incomingLength: number, currentLength: number): void => {
    const count = Math.max(incomingLength, currentLength);
    if (count === 0) {
      return;
    }
    if (view.showOnlyChanged && !view.expanded.has(id)) {
      lines.push({ kind: 'fold', id, count });
      return;
    }
    const none: ReadonlySet<number> = new Set();
    for (let k = 0; k < count; k++) {
      lines.push({
        kind: 'row',
        incoming: k < incomingLength ? paneRow(sheet, 'incoming', incoming, incomingStart + k, 'unchanged', none) : null,
        current: k < currentLength ? paneRow(sheet, 'current', current, currentStart + k, 'unchanged', none) : null,
      });
    }
  };

  if (sheet.segments.length === 0) {
    // A sheet that only one side has: show its rows as one run.
    pushUnchanged('p0', 0, 0, sheet.rows.incoming?.length ?? 0, sheet.rows.current?.length ?? 0);
    return lines;
  }
  sheet.segments.forEach((segment, index) => {
    if (segment.kind === 'unchanged') {
      pushUnchanged(`p${index}`, segment.incoming.start, segment.current.start, segment.incoming.end - segment.incoming.start, segment.current.end - segment.current.start);
      return;
    }
    const hunk = hunks.get(segment.hunkId);
    if (hunk === undefined) {
      return;
    }
    lines.push({ kind: 'bar', conflictId: hunk.id });
    const height = hunkHeight(hunk);
    for (let k = 0; k < height; k++) {
      lines.push({ kind: 'row', incoming: hunkPaneRow(sheet, hunk, 'incoming', incoming, k), current: hunkPaneRow(sheet, hunk, 'current', current, k) });
    }
  });
  return lines;
}

function resultView(result: SheetResult, view: ViewState): { columns: PaneColumn[]; lines: ResultLine[] } {
  const columns = result.columns.map((c, i) => ({ letter: columnLetters(i), header: c.header }));
  const lines: ResultLine[] = [];
  let run = 0;
  const flush = (end: number): void => {
    if (run === 0) {
      return;
    }
    const start = end - run;
    const id = `r${start}`;
    if (view.showOnlyChanged && !view.expanded.has(id)) {
      lines.push({ kind: 'fold', id, count: run });
    } else {
      for (let r = start; r < end; r++) {
        lines.push({ kind: 'row', source: 'unchanged', n: r + 1, cells: columns.map((_, c) => cellView(result.cell(r, c))) });
      }
    }
    run = 0;
  };
  const conflicts = new Map<string, { ordinal: number; total: number }>();
  result.rows.forEach((row, r) => {
    if (row.kind === 'row' && row.source === 'unchanged') {
      run++;
      return;
    }
    flush(r);
    if (row.kind === 'placeholder') {
      const known = conflicts.get(row.conflictId);
      lines.push({ kind: 'placeholder', conflictId: row.conflictId, ordinal: known?.ordinal ?? 0, total: known?.total ?? 0 });
      return;
    }
    lines.push({ kind: 'row', source: row.source, n: r + 1, cells: columns.map((_, c) => cellView(result.cell(r, c))) });
  });
  flush(result.rows.length);
  return { columns, lines };
}

function sheetView(session: MergeSession, sheet: SheetDiff, view: ViewState): SheetView {
  const incoming = paneColumns(sheet, 'incoming');
  const current = paneColumns(sheet, 'current');
  const built = buildResult(session, 'placeholder');
  const result = built.kind === 'merge' ? built.sheets.find((s) => s.key === sheet.key) : undefined;
  const rendered = result === undefined ? undefined : resultView(result, view);
  const ordinals = new Map(sheet.hunks.map((h) => [h.id, { ordinal: h.ordinal, total: h.total }]));
  const resultLines = (rendered?.lines ?? []).map((line): ResultLine => {
    if (line.kind !== 'placeholder') {
      return line;
    }
    const known = ordinals.get(line.conflictId);
    return known === undefined ? line : { ...line, ordinal: known.ordinal, total: known.total };
  });
  return {
    key: sheet.key,
    name: sheet.name,
    incomingRows: sheet.rows.incoming?.length,
    currentRows: sheet.rows.current?.length,
    incomingColumns: incoming.view,
    currentColumns: current.view,
    lines: sheetLines(sheet, view, incoming.unified, current.unified),
    resultColumns: rendered?.columns ?? [],
    resultLines,
    resultAbsent: result === undefined,
  };
}

function applyCounts(session: MergeSession, scope: 'workbook' | { sheet: string }): ApplyCounts {
  const n = unresolvedIn(session, scope).length;
  return { incoming: n, current: n, 'combination-incoming-first': n, 'combination-current-first': n };
}

export function buildSnapshot(input: SnapshotInput): Snapshot {
  const { session, view, t } = input;
  const diff = session.diff;
  const states = statesOf(session);
  const tabs: TabView[] = diff.sheets.map((sheet) => {
    const own = diff.conflicts.filter((c) => c.sheetKey === sheet.key);
    return { key: sheet.key, name: sheet.name, unresolved: own.filter((c) => (states.get(c.id)?.status ?? 'unresolved') === 'unresolved').length, conflicts: own.length };
  });
  const active = diff.sheets.find((s) => s.key === view.activeSheet) ?? diff.sheets[0];
  const resolutions = [...states.values()].filter((s) => s.status !== 'unresolved').length;
  const acceptable = unresolvedCount(session) === 0 && session.diff.blockers.length === 0;
  return {
    fileName: input.fileName,
    incomingRef: input.incomingRef,
    currentRef: input.currentRef,
    unresolved: unresolvedCount(session),
    total: diff.conflicts.length,
    resolutions,
    canUndo: canUndo(session),
    canRedo: canRedo(session),
    canAccept: acceptable,
    tabs,
    activeSheet: active?.key,
    selectedConflictId: view.selectedConflictId,
    conflicts: diff.conflicts.map((c) => conflictView(session, c, t)),
    fileConflict: diff.file === undefined ? undefined : conflictView(session, diff.file, t),
    sheet: active === undefined ? undefined : sheetView(session, active, view),
    sheetApply: active === undefined ? applyCounts(session, 'workbook') : applyCounts(session, { sheet: active.key }),
    workbookApply: applyCounts(session, 'workbook'),
    showOnlyChanged: view.showOnlyChanged,
    hasBase: diff.hasBase,
  };
}

