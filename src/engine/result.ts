import type { Action, ConflictStates } from './actions';
import type { Blocker, ColumnConflict, HunkRow, RowHunk, SheetDiff, WorkbookDiff } from './diff';
import type { Cell, Side, Version } from './model';
import { otherSide } from './model';

/**
 * The merged workbook described as references into the three versions. The writer copies rows and
 * cells from these sources; nothing here is rebuilt from scratch.
 */

/** What to do with unresolved conflicts: show a placeholder, or keep the current version (Open in Excel preview). */
export type UnresolvedPolicy = 'placeholder' | 'current';

/** `unchanged`: outside any conflict. `base`: a resolved row equal to the base. Otherwise the side it came from. */
export type RowSource = 'unchanged' | 'base' | 'current' | 'incoming';

export interface ResultRow {
  readonly kind: 'row';
  readonly source: RowSource;
  /** Version whose row supplies the compared columns. */
  readonly from: Version;
  readonly conflictId: string | undefined;
  /** True when the row stands in for an unresolved conflict (policy `current`). */
  readonly unresolved: boolean;
  readonly base: number | undefined;
  readonly current: number | undefined;
  readonly incoming: number | undefined;
}

export interface ResultPlaceholder {
  readonly kind: 'placeholder';
  readonly conflictId: string;
}

export interface ResultColumn {
  readonly unified: number;
  readonly header: string;
  readonly base: number | undefined;
  readonly current: number | undefined;
  readonly incoming: number | undefined;
}

export interface SheetResult {
  readonly key: string;
  readonly name: string;
  readonly columns: readonly ResultColumn[];
  readonly rows: readonly (ResultRow | ResultPlaceholder)[];
  /** Cell at result row `r` and result column `c`; `null` for an empty cell or a placeholder. */
  cell(r: number, c: number): Cell | null;
  /** Which version, row and column supply the cell at result row `r` and column `c`. */
  cellSource(r: number, c: number): CellSource | undefined;
}

export interface CellSource {
  readonly version: Version;
  readonly row: number;
  readonly col: number;
}

export type WorkbookResult =
  | { readonly kind: 'delete' }
  | { readonly kind: 'keep'; readonly side: Side }
  | { readonly kind: 'merge'; readonly sheets: readonly SheetResult[]; readonly problems: readonly Blocker[] };

/** The action a conflict contributes to the result, or `undefined` for a placeholder. */
export function effectiveAction(states: ConflictStates, id: string, policy: UnresolvedPolicy): { action: Action; unresolved: boolean } | undefined {
  const state = states.get(id);
  if (state !== undefined && state.status !== 'unresolved') {
    return { action: state.action, unresolved: false };
  }
  return policy === 'current' ? { action: 'current', unresolved: true } : undefined;
}

/** Presence of an item that exists on `present` sides, after `action`. */
export function presentAfter(action: Action, present: Readonly<Record<Side, boolean>>): boolean {
  switch (action) {
    case 'incoming':
      return present.incoming;
    case 'current':
      return present.current;
    default:
      return present.current || present.incoming;
  }
}

export function sheetPresence(sheet: SheetDiff, action: Action): { present: boolean; name: string } {
  const has = { current: sheet.names.current !== undefined, incoming: sheet.names.incoming !== undefined };
  const present = presentAfter(action, has);
  const first: Side = action === 'incoming' || action === 'combination-incoming-first' ? 'incoming' : 'current';
  const name = sheet.names[first] ?? sheet.names[otherSide(first)] ?? sheet.names.base ?? '';
  return { present, name };
}

export function columnPresent(sheet: SheetDiff, conflict: ColumnConflict, action: Action): boolean {
  const column = sheet.columns[conflict.column];
  return presentAfter(action, { current: column?.current !== undefined, incoming: column?.incoming !== undefined });
}

function hunkRowRef(sheet: SheetDiff, hunk: RowHunk, side: Side, row: HunkRow, conflictId: string, unresolved: boolean): ResultRow {
  const other = otherSide(side);
  let otherRow: number | undefined;
  if (row.baseRow !== undefined) {
    const linked = sheet.alignment[other]?.baseToSide[row.baseRow];
    otherRow = linked === undefined || linked < 0 ? undefined : linked;
  } else if (row.sameOnBoth) {
    const pair = hunk.sameOnBoth.find((p) => (side === 'current' ? p[0] : p[1]) === row.row);
    otherRow = pair === undefined ? undefined : side === 'current' ? pair[1] : pair[0];
  }
  return {
    kind: 'row',
    source: row.status === 'unchanged' ? 'base' : side,
    from: side,
    conflictId,
    unresolved,
    base: row.baseRow,
    current: side === 'current' ? row.row : otherRow,
    incoming: side === 'incoming' ? row.row : otherRow,
  };
}

/** Rows a hunk contributes for `action`. Rows identical on both sides appear once under Accept Combination. */
export function hunkResultRows(sheet: SheetDiff, hunk: RowHunk, action: Action, unresolved = false): ResultRow[] {
  const rows = (side: Side, skipSame: boolean): ResultRow[] =>
    (side === 'current' ? hunk.currentRows : hunk.incomingRows)
      .filter((r) => !(skipSame && r.sameOnBoth))
      .map((r) => hunkRowRef(sheet, hunk, side, r, hunk.id, unresolved));
  switch (action) {
    case 'incoming':
      return rows('incoming', false);
    case 'current':
      return rows('current', false);
    case 'combination-incoming-first':
      return [...rows('incoming', false), ...rows('current', true)];
    case 'combination-current-first':
      return [...rows('current', false), ...rows('incoming', true)];
  }
}

export function buildSheetResult(sheet: SheetDiff, states: ConflictStates, policy: UnresolvedPolicy): SheetResult | undefined {
  let name = sheet.names.current ?? sheet.names.incoming ?? sheet.name;
  if (sheet.sheetConflict !== undefined) {
    const effective = effectiveAction(states, sheet.sheetConflict.id, 'current');
    const presence = sheetPresence(sheet, (effective as { action: Action }).action);
    if (!presence.present) {
      return undefined;
    }
    name = presence.name;
  }

  const sides: Side[] = (['current', 'incoming'] as const).filter((s) => sheet.rows[s] !== undefined);
  if (sides.length === 1) {
    const side = sides[0] as Side;
    const source = sheet.rows[side] ?? [];
    const columns = sheet.columns.filter((c) => c[side] !== undefined).map(toResultColumn);
    const rows = source.map((_, r): ResultRow => ({
      kind: 'row',
      source: side,
      from: side,
      conflictId: sheet.sheetConflict?.id,
      unresolved: false,
      base: undefined,
      current: side === 'current' ? r : undefined,
      incoming: side === 'incoming' ? r : undefined,
    }));
    return {
      key: sheet.key,
      name,
      columns,
      rows,
      cell: (r, c) => {
        const col = columns[c]?.[side];
        return col === undefined ? null : (source[r]?.[col] ?? null);
      },
      cellSource: (r, c) => {
        const col = columns[c]?.[side];
        return col === undefined || r < 0 || r >= rows.length ? undefined : { version: side, row: r, col };
      },
    };
  }

  const columnConflicts = new Map(sheet.columnConflicts.map((c) => [c.column, c]));
  const columns = sheet.columns
    .filter((column) => {
      const conflict = columnConflicts.get(column.index);
      if (conflict === undefined) {
        return true;
      }
      const effective = effectiveAction(states, conflict.id, 'current') as { action: Action };
      return columnPresent(sheet, conflict, effective.action);
    })
    .map(toResultColumn);

  const hunks = new Map(sheet.hunks.map((h) => [h.id, h]));
  const rows: (ResultRow | ResultPlaceholder)[] = [];
  for (const segment of sheet.segments) {
    if (segment.kind === 'unchanged') {
      for (let k = 0; k < segment.base.end - segment.base.start; k++) {
        rows.push({
          kind: 'row',
          source: 'unchanged',
          from: 'current',
          conflictId: undefined,
          unresolved: false,
          base: segment.base.start + k,
          current: segment.current.start + k,
          incoming: segment.incoming.start + k,
        });
      }
      continue;
    }
    const hunk = hunks.get(segment.hunkId) as RowHunk;
    const effective = effectiveAction(states, hunk.id, policy);
    if (effective === undefined) {
      rows.push({ kind: 'placeholder', conflictId: hunk.id });
    } else {
      rows.push(...hunkResultRows(sheet, hunk, effective.action, effective.unresolved));
    }
  }

  const versionRows = sheet.rows;
  const cellSource = (r: number, c: number): CellSource | undefined => {
    const row = rows[r];
    const column = columns[c];
    if (row === undefined || row.kind === 'placeholder' || column === undefined) {
      return undefined;
    }
    const at = (version: Version): CellSource | undefined => {
      const index = row[version];
      const col = column[version];
      return index === undefined || col === undefined ? undefined : { version, row: index, col };
    };
    if (column.current !== undefined && column.incoming !== undefined) {
      return at(row.from);
    }
    // A column only one side has: its values come from that side's version of the row.
    const owner: Side = column.current === undefined ? 'incoming' : 'current';
    return row[owner] === undefined ? at('base') : at(owner);
  };
  return {
    key: sheet.key,
    name,
    columns,
    rows,
    cell: (r, c) => {
      const source = cellSource(r, c);
      return source === undefined ? null : (versionRows[source.version]?.[source.row]?.[source.col] ?? null);
    },
    cellSource,
  };
}

function toResultColumn(column: SheetDiff['columns'][number]): ResultColumn {
  return { unified: column.index, header: column.header, base: column.base, current: column.current, incoming: column.incoming };
}

export function buildWorkbookResult(diff: WorkbookDiff, states: ConflictStates, policy: UnresolvedPolicy): WorkbookResult {
  if (diff.file !== undefined) {
    const effective = effectiveAction(states, diff.file.id, 'current') as { action: Action };
    const kept: Side = otherSide(diff.file.deletedBy);
    const deleted = !presentAfter(effective.action, { [diff.file.deletedBy]: false, [kept]: true } as Record<Side, boolean>);
    return deleted ? { kind: 'delete' } : { kind: 'keep', side: kept };
  }
  const sheets: SheetResult[] = [];
  for (const sheet of diff.sheets) {
    const result = buildSheetResult(sheet, states, policy);
    if (result !== undefined) {
      sheets.push(result);
    }
  }
  const problems: Blocker[] = [];
  const seen = new Set<string>();
  for (const sheet of sheets) {
    const key = sheet.name.toLowerCase();
    if (seen.has(key)) {
      problems.push({ code: 'duplicate-sheet-name', sheet: sheet.name });
    }
    seen.add(key);
  }
  return { kind: 'merge', sheets, problems };
}
