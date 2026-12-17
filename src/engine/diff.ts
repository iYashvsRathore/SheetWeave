import { ErrorCodes, ExcelMergeError } from '../shared/errors';
import { cellKey, displayText, type CellKeyContext } from './cells';
import { alignColumns, type UnifiedColumn } from './columns';
import { cellReference } from './formula';
import type { DiffOptions, Range, Row, SheetModel, Side, Version, WorkbookModel } from './model';
import { SIDES } from './model';
import { alignSide, type RowKeys, type SideAlignment } from './rows';
import { diffSequences, Interner } from './sequenceDiff';

/** Classification shared by every conflict scope. */
export type ConflictKind = 'incoming-only' | 'current-only' | 'both-modified' | 'delete-vs-modify' | 'both-added';

export function isOneSided(kind: ConflictKind): kind is 'incoming-only' | 'current-only' {
  return kind === 'incoming-only' || kind === 'current-only';
}

interface ConflictCommon {
  readonly id: string;
  readonly kind: ConflictKind;
  /** Both sides made exactly the same change. */
  readonly identical: boolean;
  /** One-sided, and a base exists that proves the other side did not touch it. */
  readonly autoMergeable: boolean;
  /** 1-based position among the conflicts of its sheet (or of the file), and their number. */
  readonly ordinal: number;
  readonly total: number;
}

/** Modify/delete: one side deleted the workbook. */
export interface FileConflict extends ConflictCommon {
  readonly scope: 'file';
  readonly sheetKey: undefined;
  readonly deletedBy: Side;
}

export type SheetChange = 'unchanged' | 'renamed' | 'added' | 'deleted' | 'absent';

/** A sheet added, deleted or renamed by at least one side. */
export interface SheetConflict extends ConflictCommon {
  readonly scope: 'sheet';
  readonly sheetKey: string;
  readonly current: SheetChange;
  readonly incoming: SheetChange;
}

export type ColumnChange = 'unchanged' | 'added' | 'deleted' | 'absent';

/** A column that exists on only one side, or that both sides deleted. */
export interface ColumnConflict extends ConflictCommon {
  readonly scope: 'column';
  readonly sheetKey: string;
  /** Unified column index. */
  readonly column: number;
  readonly header: string;
  readonly current: ColumnChange;
  readonly incoming: ColumnChange;
}

export type RowStatus = 'unchanged' | 'modified' | 'added';
export type BaseRowFate = 'kept' | 'modified' | 'deleted';

export interface HunkRow {
  readonly row: number;
  readonly status: RowStatus;
  readonly baseRow: number | undefined;
  /** Unified indexes of compared columns whose value differs from the base row. */
  readonly changedColumns: readonly number[];
  /** Identical to a row of the other side inside this hunk. */
  readonly sameOnBoth: boolean;
}

export interface HunkBaseRow {
  readonly row: number;
  readonly current: BaseRowFate;
  readonly incoming: BaseRowFate;
}

/** A run of differing rows. */
export interface RowHunk extends ConflictCommon {
  readonly scope: 'rows';
  readonly sheetKey: string;
  readonly base: Range;
  readonly current: Range;
  readonly incoming: Range;
  readonly currentRows: readonly HunkRow[];
  readonly incomingRows: readonly HunkRow[];
  readonly baseRows: readonly HunkBaseRow[];
  /** Rows that are identical on both sides, as [current row, incoming row]. */
  readonly sameOnBoth: readonly (readonly [number, number])[];
  /** Base rows that Accept Combination would keep in two different versions. */
  readonly duplicatedRows: number;
}

export type Conflict = FileConflict | SheetConflict | ColumnConflict | RowHunk;

export type Segment =
  | { readonly kind: 'unchanged'; readonly base: Range; readonly current: Range; readonly incoming: Range }
  | { readonly kind: 'hunk'; readonly hunkId: string };

export type BlockerCode = 'column-moved' | 'key-column-missing' | 'duplicate-sheet-name';

/** A construct that prevents Accept Merge. Header and sheet names are shown to the user, never logged. */
export interface Blocker {
  readonly code: BlockerCode;
  readonly sheet: string;
  readonly side?: Side;
  readonly cell?: string;
  readonly header?: string;
}

export interface SheetDiff {
  /** Stable identity: `b<id>` for a base sheet, else `c<id>` or `i<id>`. */
  readonly key: string;
  readonly names: Partial<Record<Version, string>>;
  /** Display name: current, else incoming, else base. */
  readonly name: string;
  readonly rows: Partial<Record<Version, readonly Row[]>>;
  readonly columns: readonly UnifiedColumn[];
  /** Unified indexes of the columns present on both sides; rows are compared on these. */
  readonly comparedColumns: readonly number[];
  readonly keyColumn: number | undefined;
  /** Present when the sheet exists on both sides. */
  readonly alignment: Partial<Record<Side, SideAlignment>>;
  readonly rowIds: Partial<Record<Version, Int32Array>>;
  readonly sheetConflict: SheetConflict | undefined;
  readonly columnConflicts: readonly ColumnConflict[];
  readonly hunks: readonly RowHunk[];
  readonly segments: readonly Segment[];
  readonly blockers: readonly Blocker[];
}

export interface WorkbookDiff {
  readonly hasBase: boolean;
  readonly file: FileConflict | undefined;
  readonly sheets: readonly SheetDiff[];
  /** Every conflict in navigation order: file, then each sheet's sheet, column and row conflicts. */
  readonly conflicts: readonly Conflict[];
  readonly blockers: readonly Blocker[];
}

type Draft<T extends ConflictCommon> = Omit<T, 'ordinal' | 'total'>;

const EMPTY: readonly Row[] = [];

export function diffWorkbook(base: WorkbookModel | undefined, current: WorkbookModel | undefined, incoming: WorkbookModel | undefined, options: DiffOptions = {}): WorkbookDiff {
  const context: CellKeyContext = { compareStyles: options.compareStyles === true };
  if (current === undefined || incoming === undefined) {
    const present = current ?? incoming;
    if (base === undefined || present === undefined) {
      throw new ExcelMergeError(ErrorCodes.invalidMergeInput, 'The merge needs a base and at least one side, or both sides.', {
        filesChanged: false,
        nextStep: 'Run git status to check the state of the conflict, then try again.',
      });
    }
    const deletedBy: Side = current === undefined ? 'current' : 'incoming';
    const modified = workbookChanged(base, present, context);
    const file: FileConflict = {
      id: 'file',
      scope: 'file',
      sheetKey: undefined,
      deletedBy,
      kind: modified ? 'delete-vs-modify' : `${deletedBy}-only`,
      identical: false,
      autoMergeable: !modified,
      ordinal: 1,
      total: 1,
    };
    return { hasBase: true, file, sheets: [], conflicts: [file], blockers: [] };
  }

  const sheets = matchSheets(base, current, incoming).map((group) => diffSheet(group, base !== undefined, options, context));
  const conflicts: Conflict[] = [];
  const blockers: Blocker[] = [];
  for (const sheet of sheets) {
    if (sheet.sheetConflict !== undefined) {
      conflicts.push(sheet.sheetConflict);
    }
    conflicts.push(...sheet.columnConflicts, ...sheet.hunks);
    blockers.push(...sheet.blockers);
  }
  return { hasBase: base !== undefined, file: undefined, sheets, conflicts, blockers };
}

// ---------------------------------------------------------------------------------------------
// Sheet matching
// ---------------------------------------------------------------------------------------------

type SheetGroup = Partial<Record<Version, SheetModel>>;

const nameKey = (name: string): string => name.toLowerCase();

/** Pairs `others` with `references`: same ID and name, then same name, then same ID. Returns other index → reference index. */
function pairSheets(references: readonly SheetModel[], others: readonly SheetModel[]): Map<number, number> {
  const pairs = new Map<number, number>();
  const used = new Set<number>();
  const passes: ((r: SheetModel, o: SheetModel) => boolean)[] = [
    (r, o) => r.sheetId === o.sheetId && nameKey(r.name) === nameKey(o.name),
    (r, o) => nameKey(r.name) === nameKey(o.name),
    (r, o) => r.sheetId === o.sheetId,
  ];
  for (const pass of passes) {
    others.forEach((o, oi) => {
      if (pairs.has(oi)) {
        return;
      }
      const ri = references.findIndex((r, i) => !used.has(i) && pass(r, o));
      if (ri >= 0) {
        pairs.set(oi, ri);
        used.add(ri);
      }
    });
  }
  return pairs;
}

function matchSheets(base: WorkbookModel | undefined, current: WorkbookModel, incoming: WorkbookModel): SheetGroup[] {
  const baseSheets = base?.sheets ?? [];
  const groups: SheetGroup[] = baseSheets.map((sheet) => ({ base: sheet }));
  const groupOf: Record<Side, (number | undefined)[]> = { current: [], incoming: [] };
  for (const side of SIDES) {
    const sheets = (side === 'current' ? current : incoming).sheets;
    for (const [si, bi] of pairSheets(baseSheets, sheets)) {
      (groups[bi] as SheetGroup)[side] = sheets[si] as SheetModel;
      groupOf[side][si] = bi;
    }
  }
  const unmatchedCurrent = current.sheets.map((s, i) => ({ s, i })).filter(({ i }) => groupOf.current[i] === undefined);
  const unmatchedIncoming = incoming.sheets.map((s, i) => ({ s, i })).filter(({ i }) => groupOf.incoming[i] === undefined);
  for (const { s, i } of unmatchedCurrent) {
    groupOf.current[i] = groups.push({ current: s }) - 1;
  }
  const bothAdded = pairSheets(
    unmatchedCurrent.map((u) => u.s),
    unmatchedIncoming.map((u) => u.s),
  );
  unmatchedIncoming.forEach(({ s, i }, k) => {
    const ci = bothAdded.get(k);
    if (ci === undefined) {
      groupOf.incoming[i] = groups.push({ incoming: s }) - 1;
    } else {
      const g = groupOf.current[(unmatchedCurrent[ci] as { i: number }).i] as number;
      (groups[g] as SheetGroup).incoming = s;
      groupOf.incoming[i] = g;
    }
  });

  // Order: current's sheets, then sheets only incoming has after their incoming predecessor, then
  // sheets only the base has after their base predecessor.
  const order: number[] = current.sheets.map((_, i) => groupOf.current[i] as number);
  const insertAfter = (g: number, previous: number | undefined): void => {
    if (order.includes(g)) {
      return;
    }
    const at = previous === undefined ? -1 : order.indexOf(previous);
    order.splice(at + 1, 0, g);
  };
  incoming.sheets.forEach((_, i) => {
    insertAfter(groupOf.incoming[i] as number, i === 0 ? undefined : groupOf.incoming[i - 1]);
  });
  baseSheets.forEach((_, i) => {
    insertAfter(i, i === 0 ? undefined : i - 1);
  });
  return order.map((g) => groups[g] as SheetGroup);
}

// ---------------------------------------------------------------------------------------------
// Change detection used for delete-versus-modify
// ---------------------------------------------------------------------------------------------

function sheetChanged(base: SheetModel, side: SheetModel, context: CellKeyContext): boolean {
  if (base.name !== side.name || base.rows.length !== side.rows.length) {
    return true;
  }
  const columns = alignColumns({ base: base.rows, current: side.rows });
  if (columns.columns.some((c) => c.base === undefined || c.current === undefined)) {
    return true;
  }
  return base.rows.some((row, r) =>
    columns.columns.some((c) => {
      const b = c.base as number;
      const s = c.current as number;
      return cellKey(row[b], { row: r, col: b }, context) !== cellKey(side.rows[r]?.[s], { row: r, col: s }, context);
    }),
  );
}

function workbookChanged(base: WorkbookModel, side: WorkbookModel, context: CellKeyContext): boolean {
  if (base.sheets.length !== side.sheets.length) {
    return true;
  }
  const pairs = pairSheets(base.sheets, side.sheets);
  return side.sheets.some((sheet, i) => {
    const b = pairs.get(i);
    return b === undefined || b !== i || sheetChanged(base.sheets[b] as SheetModel, sheet, context);
  });
}

// ---------------------------------------------------------------------------------------------
// One sheet
// ---------------------------------------------------------------------------------------------

function sheetKeyOf(group: SheetGroup): string {
  if (group.base !== undefined) {
    return `b${group.base.sheetId}`;
  }
  return group.current === undefined ? `i${(group.incoming as SheetModel).sheetId}` : `c${group.current.sheetId}`;
}

function sideChange(base: SheetModel | undefined, side: SheetModel | undefined): SheetChange {
  if (base === undefined) {
    return side === undefined ? 'absent' : 'added';
  }
  if (side === undefined) {
    return 'deleted';
  }
  return side.name === base.name ? 'unchanged' : 'renamed';
}

function sheetConflictFor(group: SheetGroup, key: string, hasBase: boolean, context: CellKeyContext): Draft<SheetConflict> | undefined {
  const { base, current, incoming } = group;
  const change: Record<Side, SheetChange> = { current: sideChange(base, current), incoming: sideChange(base, incoming) };
  let kind: ConflictKind;
  let identical = false;
  if (current !== undefined && incoming !== undefined) {
    if (base === undefined) {
      if (current.name === incoming.name) {
        return undefined;
      }
      kind = 'both-added';
    } else if (change.current === 'unchanged' && change.incoming === 'unchanged') {
      return undefined;
    } else if (change.current === 'unchanged') {
      kind = 'incoming-only';
    } else if (change.incoming === 'unchanged') {
      kind = 'current-only';
    } else {
      kind = 'both-modified';
      identical = current.name === incoming.name;
    }
  } else if (current === undefined && incoming === undefined) {
    kind = 'both-modified';
    identical = true;
  } else {
    const present = (current ?? incoming) as SheetModel;
    const presentSide: Side = current === undefined ? 'incoming' : 'current';
    if (base === undefined) {
      kind = `${presentSide}-only`;
    } else {
      const deleter: Side = presentSide === 'current' ? 'incoming' : 'current';
      kind = sheetChanged(base, present, context) ? 'delete-vs-modify' : `${deleter}-only`;
    }
  }
  return {
    id: `sheet:${key}`,
    scope: 'sheet',
    sheetKey: key,
    kind,
    identical,
    autoMergeable: hasBase && isOneSided(kind),
    current: change.current,
    incoming: change.incoming,
  };
}

interface Keyed {
  readonly keys: Partial<Record<Version, RowKeys>>;
  readonly keyColumn: number | undefined;
  readonly blockers: Blocker[];
}

function rowKeys(
  group: SheetGroup,
  columns: readonly UnifiedColumn[],
  compared: readonly number[],
  toUnified: Readonly<Record<Version, readonly number[]>>,
  displayName: string,
  options: DiffOptions,
  context: CellKeyContext,
): Keyed {
  const blockers: Blocker[] = [];
  let keyColumn: number | undefined;
  const wanted = [group.current?.name, group.incoming?.name, group.base?.name]
    .map((name) => (name === undefined ? undefined : options.keyColumns?.[name]))
    .find((header) => header !== undefined);
  if (wanted !== undefined) {
    const target = wanted.trim().toLowerCase();
    keyColumn = compared.find((u) => (columns[u] as UnifiedColumn).header.trim().toLowerCase() === target);
    if (keyColumn === undefined) {
      blockers.push({ code: 'key-column-missing', sheet: displayName, header: wanted });
    }
  }
  const keyPosition = keyColumn === undefined ? -1 : compared.indexOf(keyColumn);
  const interner = new Interner();
  const keys: Partial<Record<Version, RowKeys>> = {};
  for (const version of ['base', 'current', 'incoming'] as const) {
    const rows = group[version]?.rows ?? (version === 'base' ? EMPTY : undefined);
    if (rows === undefined) {
      continue;
    }
    const map = toUnified[version];
    const versionContext: CellKeyContext = { ...context, mapColumn: (c) => map[c] ?? c };
    const rowIds = new Int32Array(rows.length);
    const alignIds = new Int32Array(rows.length);
    const cellKeys: string[][] = [];
    rows.forEach((row, r) => {
      const cells = compared.map((u) => {
        const col = (columns[u] as UnifiedColumn)[version];
        return col === undefined ? '' : cellKey(row[col], { row: r, col }, versionContext);
      });
      const joined = cells.join('\u0001');
      cellKeys.push(cells);
      rowIds[r] = interner.id(`r${joined}`);
      const key = keyPosition < 0 ? '' : (cells[keyPosition] as string);
      alignIds[r] = keyPosition < 0 ? rowIds[r] : interner.id(key === '' ? `r${joined}` : `k${key}`);
    });
    keys[version] = { rowIds, alignIds, cellKeys };
  }
  return { keys, keyColumn, blockers };
}

interface Group {
  start: number;
  end: number;
  readonly regions: Record<Side, { baseStart: number; baseEnd: number; sideStart: number; sideEnd: number }[]>;
}

type GroupRegion = Group['regions'][Side][number];

/** A change that only edits or removes rows: it adds no rows beyond the ones it replaces. */
const addsNoRows = (region: GroupRegion): boolean => region.sideEnd - region.sideStart <= region.baseEnd - region.baseStart;

/**
 * Whether a region that merely touches a group (shares only its edge) is a separate hunk. A pure
 * insertion by one side next to an edit or deletion by the other side does not conflict with it:
 * the base rows the edit covers are not the ones the insertion sits between. Keeping them in one hunk
 * would make Accept Combination list the other side's unchanged copy of the edited row twice.
 * Everything else that touches stays together: same-side neighbours, insertions by both sides at
 * the same place, and a change that also inserts rows at that edge.
 */
function separateFromNeighbour(group: Group, side: Side, region: GroupRegion): boolean {
  if (region.baseStart !== group.end || group.regions[side].length > 0) {
    return false;
  }
  const other: Side = side === 'current' ? 'incoming' : 'current';
  const groupIsInsertion = group.start === group.end;
  const regionIsInsertion = region.baseStart === region.baseEnd;
  if (regionIsInsertion === groupIsInsertion) {
    return false;
  }
  return regionIsInsertion ? group.regions[other].every(addsNoRows) : addsNoRows(region);
}

function diffSheet(group: SheetGroup, hasBase: boolean, options: DiffOptions, context: CellKeyContext): SheetDiff {
  const key = sheetKeyOf(group);
  const names: Partial<Record<Version, string>> = {};
  const rows: Partial<Record<Version, readonly Row[]>> = {};
  for (const version of ['base', 'current', 'incoming'] as const) {
    const sheet = group[version];
    if (sheet !== undefined) {
      names[version] = sheet.name;
      rows[version] = sheet.rows;
    }
  }
  const name = names.current ?? names.incoming ?? names.base ?? '';
  const alignment = alignColumns(rows);
  const columns = alignment.columns;
  const blockers: Blocker[] = alignment.moved.map((m) => ({ code: 'column-moved', sheet: name, side: m.side, header: m.header, cell: cellReference({ row: 0, col: m.column }) }));
  const sheetDraft = sheetConflictFor(group, key, hasBase, context);
  const finish = (columnDrafts: Draft<ColumnConflict>[], hunkDrafts: Draft<RowHunk>[], rest: Omit<SheetDiff, 'key' | 'names' | 'name' | 'rows' | 'columns' | 'sheetConflict' | 'columnConflicts' | 'hunks' | 'blockers'>, extraBlockers: Blocker[]): SheetDiff => {
    const total = (sheetDraft === undefined ? 0 : 1) + columnDrafts.length + hunkDrafts.length;
    let ordinal = 0;
    const numbered = <T extends ConflictCommon>(draft: Draft<T>): T => ({ ...draft, ordinal: ++ordinal, total }) as T;
    return {
      key,
      names,
      name,
      rows,
      columns,
      sheetConflict: sheetDraft === undefined ? undefined : numbered<SheetConflict>(sheetDraft),
      columnConflicts: columnDrafts.map((d) => numbered<ColumnConflict>(d)),
      hunks: hunkDrafts.map((d) => numbered<RowHunk>(d)),
      blockers: [...blockers, ...extraBlockers],
      ...rest,
    };
  };

  if (group.current === undefined || group.incoming === undefined) {
    return finish([], [], { comparedColumns: [], keyColumn: undefined, alignment: {}, rowIds: {}, segments: [] }, []);
  }

  const compared = columns.filter((c) => c.current !== undefined && c.incoming !== undefined).map((c) => c.index);
  const keyed = rowKeys(group, columns, compared, alignment.toUnified, name, options, context);
  const keyMode = keyed.keyColumn !== undefined;
  const baseKeys = keyed.keys.base as RowKeys;
  const sideKeys: Record<Side, RowKeys> = { current: keyed.keys.current as RowKeys, incoming: keyed.keys.incoming as RowKeys };
  const aligned: Record<Side, SideAlignment> = {
    current: alignSide(baseKeys, sideKeys.current, keyMode),
    incoming: alignSide(baseKeys, sideKeys.incoming, keyMode),
  };
  const baseSheetExists = group.base !== undefined;

  const columnDrafts = columns
    .filter((c) => c.current === undefined || c.incoming === undefined)
    .map((column) => columnConflict(key, column, group, aligned, baseSheetExists, context));

  const { hunks, segments } = buildHunks(key, baseKeys, sideKeys, aligned, compared, baseSheetExists);
  return finish(
    columnDrafts,
    hunks,
    {
      comparedColumns: compared,
      keyColumn: keyed.keyColumn,
      alignment: aligned,
      rowIds: { base: baseKeys.rowIds, current: sideKeys.current.rowIds, incoming: sideKeys.incoming.rowIds },
      segments,
    },
    keyed.blockers,
  );
}

function columnConflict(
  key: string,
  column: UnifiedColumn,
  group: SheetGroup,
  aligned: Record<Side, SideAlignment>,
  baseSheetExists: boolean,
  context: CellKeyContext,
): Draft<ColumnConflict> {
  const change = (side: Side): ColumnChange => {
    const present = column[side] !== undefined;
    if (column.base === undefined) {
      return present ? 'added' : 'absent';
    }
    return present ? 'unchanged' : 'deleted';
  };
  const current = change('current');
  const incoming = change('incoming');
  let kind: ConflictKind;
  let identical = false;
  const owner: Side | undefined = column.current !== undefined ? 'current' : column.incoming !== undefined ? 'incoming' : undefined;
  if (owner === undefined) {
    kind = 'both-modified';
    identical = true;
  } else {
    const other: Side = owner === 'current' ? 'incoming' : 'current';
    const ownerChange = owner === 'current' ? current : incoming;
    if (ownerChange === 'added') {
      kind = `${owner}-only`;
    } else {
      kind = ownerTouched(column, owner, group, aligned[owner], context) ? 'delete-vs-modify' : `${other}-only`;
    }
  }
  return {
    id: `column:${key}:${column.index}`,
    scope: 'column',
    sheetKey: key,
    column: column.index,
    header: column.header,
    kind,
    identical,
    autoMergeable: baseSheetExists && isOneSided(kind),
    current,
    incoming,
  };
}

/** Whether the side that kept a column changed any of its cells relative to the base. */
function ownerTouched(column: UnifiedColumn, owner: Side, group: SheetGroup, alignment: SideAlignment, context: CellKeyContext): boolean {
  const baseRows = group.base?.rows ?? EMPTY;
  const sideRows = (group[owner] as SheetModel).rows;
  const sideCol = column[owner] as number;
  const baseCol = column.base as number;
  for (let s = 0; s < sideRows.length; s++) {
    const b = alignment.sideToBase[s] as number;
    const sideCell = cellKey(sideRows[s]?.[sideCol], { row: s, col: sideCol }, context);
    const baseCell = b < 0 ? '' : cellKey(baseRows[b]?.[baseCol], { row: b, col: baseCol }, context);
    if (sideCell !== baseCell) {
      return true;
    }
  }
  return false;
}

function buildHunks(
  key: string,
  baseKeys: RowKeys,
  sideKeys: Record<Side, RowKeys>,
  aligned: Record<Side, SideAlignment>,
  compared: readonly number[],
  baseSheetExists: boolean,
): { hunks: Draft<RowHunk>[]; segments: Segment[] } {
  const tagged = SIDES.flatMap((side) => aligned[side].regions.map((region) => ({ side, region })));
  tagged.sort((x, y) => x.region.baseStart - y.region.baseStart || x.region.baseEnd - y.region.baseEnd);
  const groups: Group[] = [];
  for (const { side, region } of tagged) {
    const last = groups[groups.length - 1];
    if (last !== undefined && region.baseStart <= last.end && !separateFromNeighbour(last, side, region)) {
      last.end = Math.max(last.end, region.baseEnd);
      last.regions[side].push(region);
    } else {
      groups.push({ start: region.baseStart, end: region.baseEnd, regions: { current: side === 'current' ? [region] : [], incoming: side === 'incoming' ? [region] : [] } });
    }
  }

  const hunks: Draft<RowHunk>[] = [];
  const segments: Segment[] = [];
  const delta: Record<Side, number> = { current: 0, incoming: 0 };
  let previousBaseEnd = 0;
  const previousSideEnd: Record<Side, number> = { current: 0, incoming: 0 };
  const sideRange = (side: Side, g: Group): Range => {
    const regions = g.regions[side];
    const first = regions[0];
    const last = regions[regions.length - 1];
    if (first === undefined || last === undefined) {
      return { start: g.start + delta[side], end: g.end + delta[side] };
    }
    return { start: first.sideStart - (first.baseStart - g.start), end: last.sideEnd + (g.end - last.baseEnd) };
  };
  const pushUnchanged = (baseEnd: number, sideEnd: Record<Side, number>): void => {
    if (baseEnd > previousBaseEnd) {
      segments.push({
        kind: 'unchanged',
        base: { start: previousBaseEnd, end: baseEnd },
        current: { start: previousSideEnd.current, end: sideEnd.current },
        incoming: { start: previousSideEnd.incoming, end: sideEnd.incoming },
      });
    }
  };

  for (const g of groups) {
    const ranges: Record<Side, Range> = { current: sideRange('current', g), incoming: sideRange('incoming', g) };
    pushUnchanged(g.start, { current: ranges.current.start, incoming: ranges.incoming.start });
    for (const side of SIDES) {
      delta[side] += ranges[side].end - ranges[side].start - (g.end - g.start);
      previousSideEnd[side] = ranges[side].end;
    }
    previousBaseEnd = g.end;

    const touched: Record<Side, boolean> = { current: g.regions.current.length > 0, incoming: g.regions.incoming.length > 0 };
    const slice = (side: Side): number[] => Array.from(sideKeys[side].rowIds.subarray(ranges[side].start, ranges[side].end));
    const same = diffSequences(slice('current'), slice('incoming'));
    const sameOnBoth = same.a.map((c, k) => [ranges.current.start + c, ranges.incoming.start + (same.b[k] as number)] as const);
    const sameSet: Record<Side, Set<number>> = { current: new Set(sameOnBoth.map((p) => p[0])), incoming: new Set(sameOnBoth.map((p) => p[1])) };

    const hunkRows = (side: Side): HunkRow[] => {
      const a = aligned[side];
      const out: HunkRow[] = [];
      for (let s = ranges[side].start; s < ranges[side].end; s++) {
        const b = a.sideToBase[s] as number;
        const status: RowStatus = b < 0 ? 'added' : a.identical[s] === 1 ? 'unchanged' : 'modified';
        const changedColumns: number[] = [];
        if (status === 'modified') {
          const sideCells = sideKeys[side].cellKeys[s] ?? [];
          const baseCells = baseKeys.cellKeys[b] ?? [];
          compared.forEach((u, p) => {
            if (sideCells[p] !== baseCells[p]) {
              changedColumns.push(u);
            }
          });
        }
        out.push({ row: s, status, baseRow: b < 0 ? undefined : b, changedColumns, sameOnBoth: sameSet[side].has(s) });
      }
      return out;
    };
    const fate = (side: Side, b: number): BaseRowFate => {
      const s = aligned[side].baseToSide[b] as number;
      return s < 0 ? 'deleted' : aligned[side].identical[s] === 1 ? 'kept' : 'modified';
    };
    const baseRows: HunkBaseRow[] = [];
    let duplicatedRows = 0;
    let deleteVsModify = false;
    for (let b = g.start; b < g.end; b++) {
      const current = fate('current', b);
      const incoming = fate('incoming', b);
      baseRows.push({ row: b, current, incoming });
      if ((current === 'deleted' && incoming === 'modified') || (incoming === 'deleted' && current === 'modified')) {
        deleteVsModify = true;
      }
      const c = aligned.current.baseToSide[b] as number;
      const i = aligned.incoming.baseToSide[b] as number;
      if (c >= 0 && i >= 0 && sideKeys.current.rowIds[c] !== sideKeys.incoming.rowIds[i]) {
        duplicatedRows++;
      }
    }
    let kind: ConflictKind;
    if (!touched.current) {
      kind = 'incoming-only';
    } else if (!touched.incoming) {
      kind = 'current-only';
    } else if (g.start === g.end) {
      kind = 'both-added';
    } else if (deleteVsModify) {
      kind = 'delete-vs-modify';
    } else {
      kind = 'both-modified';
    }
    const currentIds = slice('current');
    const incomingIds = slice('incoming');
    const identical = currentIds.length === incomingIds.length && currentIds.every((id, k) => id === incomingIds[k]);
    const id = `rows:${key}:${g.start}-${g.end}`;
    hunks.push({
      id,
      scope: 'rows',
      sheetKey: key,
      kind,
      identical,
      autoMergeable: baseSheetExists && isOneSided(kind),
      base: { start: g.start, end: g.end },
      current: ranges.current,
      incoming: ranges.incoming,
      currentRows: hunkRows('current'),
      incomingRows: hunkRows('incoming'),
      baseRows,
      sameOnBoth,
      duplicatedRows,
    });
    segments.push({ kind: 'hunk', hunkId: id });
  }
  pushUnchanged(baseKeys.rowIds.length, { current: sideKeys.current.rowIds.length, incoming: sideKeys.incoming.rowIds.length });
  return { hunks, segments };
}

/** Display rows a hunk occupies in both panes: the larger of the two sides. */
export function hunkHeight(hunk: RowHunk): number {
  return Math.max(hunk.current.end - hunk.current.start, hunk.incoming.end - hunk.incoming.start);
}

/** Filler rows a pane shows under a hunk so both panes stay aligned. */
export function fillerRows(hunk: RowHunk, side: Side): number {
  return hunkHeight(hunk) - (hunk[side].end - hunk[side].start);
}

/** Text of a row's key cell, for duplicate-key warnings. */
export function keyText(sheet: SheetDiff, version: Version, row: number): string {
  const column = sheet.keyColumn === undefined ? undefined : sheet.columns[sheet.keyColumn]?.[version];
  return column === undefined ? '' : displayText(sheet.rows[version]?.[row]?.[column]);
}
