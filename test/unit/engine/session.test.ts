import { describe, expect, it } from 'vitest';
import {
  acceptMergeCheck,
  adjacentConflict,
  applyToScope,
  buildResult,
  canRedo,
  canUndo,
  cellKey,
  diffWorkbook,
  displayText,
  headerKey,
  previewResolution,
  redo,
  reset,
  resolve,
  revert,
  stateOf,
  undo,
  unresolvedCount,
  type ColumnConflict,
  type RowHunk,
  type SheetConflict,
} from '../../../src/engine';
import { ExcelMergeError } from '../../../src/shared/errors';
import { book, merged, resultSheet, session, sheet, table, type In } from './helpers';

const header = ['ID', 'Name', 'Qty'];
const rows = (...data: (readonly In[])[]): (readonly In[])[] => [header, ...data];
const base = book(sheet('S', 1, rows(['A', 'Ann', 1], ['B', 'Ben', 2], ['C', 'Cy', 3], ['D', 'Dee', 4], ['E', 'Eve', 5])));
const current = book(sheet('S', 1, rows(['A', 'Ann', 10], ['B', 'Ben', 2], ['C', 'Cy', 3], ['D', 'Dee', 4], ['E', 'Eve', 50])));
const incoming = book(sheet('S', 1, rows(['A', 'Ann', 1], ['B', 'Ben', 2], ['C', 'Cy', 30], ['D', 'Dee', 4], ['E', 'Eve', 5])));
const hunkIds = (s: ReturnType<typeof session>): string[] => s.diff.conflicts.map((c) => c.id);

describe('session history', () => {
  const s = session(base, current, incoming);
  const [h1, h2, h3] = hunkIds(s) as [string, string, string];

  it('undoes and redoes resolutions, and a new action clears redo', () => {
    expect(hunkIds(s)).toHaveLength(3);
    expect(canUndo(s)).toBe(false);
    const a = resolve(s, [h1], 'incoming').session;
    const b = resolve(a, [h2], 'current').session;
    expect(stateOf(b, h2)).toEqual({ status: 'resolved', action: 'current' });
    const back = undo(b);
    expect(stateOf(back, h2)).toEqual({ status: 'unresolved' });
    expect(stateOf(back, h1)).toEqual({ status: 'resolved', action: 'incoming' });
    expect(canRedo(back)).toBe(true);
    expect(stateOf(redo(back), h2)).toEqual({ status: 'resolved', action: 'current' });
    const branched = resolve(back, [h3], 'incoming').session;
    expect(canRedo(branched)).toBe(false);
    expect(undo(s)).toBe(s);
    expect(redo(s)).toBe(s);
  });

  it('adds no history entry when nothing changes', () => {
    const a = resolve(s, [h1], 'incoming');
    const again = resolve(a.session, [h1], 'incoming');
    expect(again.changed).toEqual([]);
    expect(again.session).toBe(a.session);
    expect(revert(s, [h1]).session).toBe(s);
  });

  it('reverts to unresolved, and reset restores the initial state', () => {
    const auto = session(base, current, incoming, true);
    expect(stateOf(auto, h1).status).toBe('auto-merged');
    const reverted = revert(auto, [h1]).session;
    expect(stateOf(reverted, h1)).toEqual({ status: 'unresolved' });
    const changed = resolve(reverted, [h2], 'incoming').session;
    const restored = reset(changed, { sheet: 'b1' });
    expect([...restored.changed].sort()).toEqual([h1, h2].sort());
    expect(stateOf(restored.session, h1)).toEqual(stateOf(auto, h1));
    expect(stateOf(reset(changed, 'workbook').session, h2)).toEqual(stateOf(auto, h2));
  });

  it('applies to scope only the unresolved conflicts', () => {
    const auto = session(base, current, incoming, true);
    const one = resolve(revert(auto, [h1, h2, h3]).session, [h1], 'current').session;
    const applied = applyToScope(one, { sheet: 'b1' }, 'incoming');
    expect([...applied.changed].sort()).toEqual([h2, h3].sort());
    expect(stateOf(applied.session, h1)).toEqual({ status: 'resolved', action: 'current' });
    expect(applyToScope(auto, 'workbook', 'current').changed).toEqual([]);
    expect(applyToScope(auto, { sheet: 'nope' }, 'current').changed).toEqual([]);
  });

  it('rejects unknown conflicts with a typed error', () => {
    expect(() => resolve(s, ['rows:x'], 'current')).toThrow(ExcelMergeError);
    expect(() => revert(s, ['rows:x'])).toThrow(/no longer exists/);
    expect(() => stateOf(s, 'rows:x')).toThrow(expect.objectContaining({ code: 'EMR0101', filesChanged: false }) as Error);
    expect(() => adjacentConflict(s, 'rows:x', 'next')).toThrow(ExcelMergeError);
  });
});

describe('navigation', () => {
  const s = session(base, current, incoming);
  const [h1, h2, h3] = hunkIds(s) as [string, string, string];

  it('moves between conflicts and wraps around', () => {
    expect(adjacentConflict(s, undefined, 'next')).toBe(h1);
    expect(adjacentConflict(s, undefined, 'previous')).toBe(h3);
    expect(adjacentConflict(s, h1, 'next')).toBe(h2);
    expect(adjacentConflict(s, h3, 'next')).toBe(h1);
    expect(adjacentConflict(s, h1, 'previous')).toBe(h3);
  });

  it('skips resolved conflicts when asked', () => {
    const r = resolve(s, [h1, h2], 'current').session;
    expect(adjacentConflict(r, h1, 'next', true)).toBe(h3);
    expect(adjacentConflict(r, h3, 'next', true)).toBe(h3);
    expect(adjacentConflict(resolve(r, [h3], 'current').session, h3, 'next', true)).toBeUndefined();
    const empty = session(base, base, base);
    expect(adjacentConflict(empty, undefined, 'next')).toBeUndefined();
    expect(acceptMergeCheck(empty).ok).toBe(true);
  });
});

describe('result rows and previews', () => {
  const s = session(base, current, incoming);
  const [h1] = hunkIds(s) as [string];

  it('shows placeholders, or current rows for an Open in Excel preview', () => {
    expect(table(resultSheet(s, 'S'))[1]).toEqual(['⚠']);
    const preview = resultSheet(s, 'S', 'current');
    expect(table(preview)[1]).toEqual(['A', 'Ann', '10']);
    expect(preview.rows[1]).toMatchObject({ kind: 'row', unresolved: true, source: 'current' });
    expect(preview.cell(99, 0)).toBeNull();
    expect(preview.cell(1, 99)).toBeNull();
  });

  it('labels resolved rows by source', () => {
    const r = resultSheet(resolve(s, [h1], 'incoming').session, 'S');
    expect(r.rows[1]).toMatchObject({ source: 'base', conflictId: h1 });
    expect(r.rows[2]).toMatchObject({ source: 'unchanged', conflictId: undefined });
    const c = resultSheet(resolve(s, [h1], 'current').session, 'S');
    expect(c.rows[1]).toMatchObject({ source: 'current' });
  });

  it('counts kept and discarded rows', () => {
    expect(previewResolution(s, [h1], 'incoming')).toEqual({
      conflicts: 1,
      rowsKept: 1,
      rowsDiscarded: 1,
      duplicatedRows: 0,
      duplicateKeys: [],
      columnsKept: 0,
      columnsDiscarded: 0,
      sheetsKept: 0,
      sheetsDiscarded: 0,
    });
    const resolved = resolve(s, [h1], 'incoming').session;
    expect(previewResolution(resolved, [h1], 'incoming').conflicts).toBe(0);
    expect(previewResolution(s, [h1], 'combination-current-first')).toMatchObject({ rowsKept: 2, duplicatedRows: 1 });
  });

  it('flags a change both sides made identically', () => {
    const both = book(sheet('S', 1, rows(['A', 'Ann', 7], ['B', 'Ben', 2], ['C', 'Cy', 3], ['D', 'Dee', 4], ['E', 'Eve', 5])));
    const same = session(base, both, both, true);
    const [hunk] = same.diff.conflicts as [RowHunk];
    expect(hunk).toMatchObject({ kind: 'both-modified', identical: true, duplicatedRows: 0, sameOnBoth: [[1, 1]] });
    expect(unresolvedCount(same)).toBe(1);
    expect(table(resultSheet(resolve(same, [hunk.id], 'combination-incoming-first').session, 'S'))).toHaveLength(6);
  });
});

describe('key column', () => {
  const keyed = { keyColumns: { S: 'id' } };
  // Current rewrites every non-key cell of B; without a key that looks like a deletion plus an addition.
  const cur = book(sheet('S', 1, rows(['A', 'Ann', 1], ['B', 'Bo', 20], ['C', 'Cy', 3])));
  const inc = book(sheet('S', 1, rows(['A', 'Ann', 1], ['B', 'Bea', 21], ['C', 'Cy', 3])));
  const b3 = book(sheet('S', 1, rows(['A', 'Ann', 1], ['B', 'Ben', 2], ['C', 'Cy', 3])));

  it('links modified rows by key', () => {
    const withKey = session(b3, cur, inc, false, keyed);
    const [hunk] = withKey.diff.conflicts as [RowHunk];
    expect(withKey.diff.sheets[0]?.keyColumn).toBe(0);
    expect(hunk.currentRows[0]).toMatchObject({ status: 'modified', baseRow: 2, changedColumns: [1, 2] });
    const without = session(b3, cur, inc);
    expect((without.diff.conflicts[0] as RowHunk).currentRows[0]).toMatchObject({ status: 'added', baseRow: undefined });
  });

  it('warns before creating duplicate keys', () => {
    const s = session(b3, cur, inc, false, keyed);
    const [hunk] = s.diff.conflicts as [RowHunk];
    expect(previewResolution(s, [hunk.id], 'combination-incoming-first')).toMatchObject({ duplicateKeys: ['B'], duplicatedRows: 1 });
    expect(previewResolution(s, [hunk.id], 'incoming').duplicateKeys).toEqual([]);
  });

  it('aligns rows without a key by content', () => {
    const blanks = book(sheet('S', 1, rows([null, 'x', 1], ['B', 'Ben', 2])));
    const s = session(blanks, blanks, book(sheet('S', 1, rows([null, 'x', 1], ['B', 'Ben', 3]))), false, keyed);
    expect((s.diff.conflicts[0] as RowHunk).base).toEqual({ start: 2, end: 3 });
  });

  it('blocks Accept Merge when the key column does not exist', () => {
    const s = session(b3, cur, inc, false, { keyColumns: { S: 'Missing' } });
    expect(s.diff.blockers).toEqual([{ code: 'key-column-missing', sheet: 'S', header: 'Missing' }]);
    const check = acceptMergeCheck(applyToScope(s, 'workbook', 'current').session);
    expect(check.ok).toBe(false);
    expect(check.unresolved).toBe(0);
  });
});

describe('cells', () => {
  it('compares type, value and formula; styles only on request', () => {
    const ctx = { compareStyles: false };
    const at = { row: 0, col: 0 };
    expect(cellKey(null, at, ctx)).toBe('');
    expect(cellKey({ value: { type: 'blank' } }, at, ctx)).toBe('');
    expect(cellKey({ value: { type: 'number', value: -0 } }, at, ctx)).toBe(cellKey({ value: { type: 'number', value: 0 } }, at, ctx));
    expect(cellKey({ value: { type: 'string', value: '1' } }, at, ctx)).not.toBe(cellKey({ value: { type: 'number', value: 1 } }, at, ctx));
    expect(cellKey({ value: { type: 'boolean', value: true } }, at, ctx)).toBe('b1');
    expect(cellKey({ value: { type: 'boolean', value: false } }, at, ctx)).toBe('b0');
    expect(cellKey({ value: { type: 'error', value: '#N/A' } }, at, ctx)).toBe('e#N/A');
    expect(cellKey({ value: { type: 'number', value: 1 }, formula: 'B1' }, at, ctx)).toBe(cellKey({ value: { type: 'number', value: 2 }, formula: 'B1' }, at, ctx));
    expect(cellKey({ value: { type: 'number', value: 1 }, style: 's1' }, at, { compareStyles: true })).toBe('n1\u0002s1');
    expect(cellKey({ value: { type: 'number', value: 1 }, style: 's1' }, at, ctx)).toBe('n1');
  });

  it('shows values as text', () => {
    expect([true, false, 1.5, 'x', null].map((v) => displayText(v === null ? null : { value: typeof v === 'boolean' ? { type: 'boolean', value: v } : typeof v === 'number' ? { type: 'number', value: v } : { type: 'string', value: v } }))).toEqual(['TRUE', 'FALSE', '1.5', 'x', '']);
    expect(displayText({ value: { type: 'error', value: '#REF!' } })).toBe('#REF!');
    expect(displayText({ value: { type: 'blank' } })).toBe('');
    expect(headerKey({ value: { type: 'string', value: '  Name ' } })).toBe('name');
  });

  it('ignores style-only changes by default', () => {
    const plain = book(sheet('S', 1, [['A'], [{ v: 1, s: 'plain' }]]));
    const bold = book(sheet('S', 1, [['A'], [{ v: 1, s: 'bold' }]]));
    expect(diffWorkbook(plain, bold, plain).conflicts).toEqual([]);
    expect(diffWorkbook(plain, bold, plain, { compareStyles: true }).conflicts).toHaveLength(1);
  });

  it('compares formulas across an inserted column', () => {
    const b = book(sheet('S', 1, [['A', 'B', 'Total'], [1, 2, { f: 'A2+B2', v: 3 }], [4, 5, { f: 'A3+B3', v: 9 }]]));
    const i = book(sheet('S', 1, [['A', 'New', 'B', 'Total'], [1, 'x', 2, { f: 'A2+C2', v: 3 }], [4, 'y', 5, { f: 'A3+C3', v: 9 }]]));
    const s = session(b, b, i);
    expect(s.diff.conflicts.map((c) => c.scope)).toEqual(['column']);
    // Result cells are the source cells verbatim; the writer re-targets references to the result layout.
    const kept = resultSheet(applyToScope(s, 'workbook', 'incoming').session, 'S');
    expect(table(kept, true)[1]).toEqual(['1', 'x', '2', '=A2+B2']);
    expect(kept.rows[1]).toMatchObject({ from: 'current', current: 1, incoming: 1 });
  });
});

describe('columns', () => {
  const b = book(sheet('S', 1, [['ID', 'Name', 'Note'], [1, 'a', 'n1'], [2, 'b', 'n2']]));

  it('treats a column deleted by one side as one-sided unless the other side edited it', () => {
    const dropped = book(sheet('S', 1, [['ID', 'Name'], [1, 'a'], [2, 'b']]));
    const s = session(b, dropped, b, true);
    expect(s.diff.conflicts).toEqual([expect.objectContaining({ scope: 'column', kind: 'current-only', current: 'deleted', incoming: 'unchanged', autoMergeable: true })]);
    expect(table(resultSheet(s, 'S'))[0]).toEqual(['ID', 'Name']);
    const edited = book(sheet('S', 1, [['ID', 'Name', 'Note'], [1, 'a', 'changed'], [2, 'b', 'n2']]));
    const conflict = session(b, dropped, edited).diff.conflicts[0] as ColumnConflict;
    expect(conflict).toMatchObject({ kind: 'delete-vs-modify', header: 'Note' });
    const added = book(sheet('S', 1, [['ID', 'Name', 'Note'], [1, 'a', 'n1'], [2, 'b', 'n2'], [3, 'c', 'new']]));
    expect((session(b, dropped, added).diff.conflicts.find((c) => c.scope === 'column') as ColumnConflict).kind).toBe('delete-vs-modify');
  });

  it('keeps a deleted column from the base when the other side has no version of the row', () => {
    const dropped = book(sheet('S', 1, [['ID', 'Name'], [1, 'a'], [2, 'b']]));
    const inc = book(sheet('S', 1, [['ID', 'Name', 'Note'], [1, 'a', 'n1']]));
    const s = session(b, dropped, inc);
    const col = s.diff.conflicts.find((c) => c.scope === 'column') as ColumnConflict;
    const rowHunk = s.diff.conflicts.find((c) => c.scope === 'rows') as RowHunk;
    const r = resultSheet(resolve(resolve(s, [col.id], 'incoming').session, [rowHunk.id], 'current').session, 'S');
    expect(table(r)).toEqual([
      ['ID', 'Name', 'Note'],
      ['1', 'a', 'n1'],
      ['2', 'b', 'n2'],
    ]);
  });

  it('lists a column both sides deleted as an identical change', () => {
    const dropped = book(sheet('S', 1, [['ID', 'Name'], [1, 'a'], [2, 'b']]));
    const s = session(b, dropped, dropped);
    expect(s.diff.conflicts).toEqual([expect.objectContaining({ scope: 'column', kind: 'both-modified', identical: true, current: 'deleted', incoming: 'deleted' })]);
    expect(table(resultSheet(applyToScope(s, 'workbook', 'combination-incoming-first').session, 'S'))[0]).toEqual(['ID', 'Name']);
  });

  it('compares a column both sides added under the same header', () => {
    const cur = book(sheet('S', 1, [['ID', 'Name', 'Note', 'Tag'], [1, 'a', 'n1', 'x'], [2, 'b', 'n2', 'y']]));
    const inc = book(sheet('S', 1, [['ID', 'Name', 'Note', 'Tag'], [1, 'a', 'n1', 'x'], [2, 'b', 'n2', 'z']]));
    const s = session(b, cur, inc);
    expect(s.diff.sheets[0]?.comparedColumns).toEqual([0, 1, 2, 3]);
    expect(s.diff.conflicts.some((c) => c.scope === 'column')).toBe(false);
    expect(s.diff.conflicts).toEqual([expect.objectContaining({ scope: 'rows', kind: 'both-modified', sameOnBoth: [[0, 0], [1, 1]] })]);
  });

  it('blocks a column that a side moved', () => {
    const moved = book(sheet('S', 1, [['Note', 'ID', 'Name', 'Extra'], ['n1', 1, 'a', 0], ['n2', 2, 'b', 0]]));
    const s = session(b, moved, b);
    expect(s.diff.blockers).toEqual([{ code: 'column-moved', sheet: 'S', side: 'current', header: 'Note', cell: 'A1' }]);
    expect(acceptMergeCheck(applyToScope(s, 'workbook', 'current').session).ok).toBe(false);
  });

  it('matches columns of add/add workbooks by header when widths differ', () => {
    const cur = book(sheet('S', 1, [['ID', 'Name'], [1, 'a']]));
    const inc = book(sheet('S', 1, [['ID', 'Owner', 'Name'], [1, 'o', 'a']]));
    const s = session(undefined, cur, inc, true);
    expect(s.diff.conflicts.map((c) => [c.scope, c.kind, c.autoMergeable])).toEqual([
      ['column', 'incoming-only', false],
      ['rows', 'both-added', false],
    ]);
    expect(previewResolution(s, [s.diff.conflicts[0]?.id ?? ''], 'incoming')).toMatchObject({ columnsKept: 1 });
  });
});

describe('sheets', () => {
  const s1 = sheet('One', 1, [['A'], [1]]);
  const s2 = sheet('Two', 2, [['A'], [2]]);

  it('lists a sheet both sides deleted as an identical change', () => {
    const s = session(book(s1, s2), book(s1), book(s1));
    expect(s.diff.conflicts).toEqual([expect.objectContaining({ scope: 'sheet', kind: 'both-modified', identical: true, current: 'deleted', incoming: 'deleted' })]);
    expect(merged(buildResult(applyToScope(s, 'workbook', 'combination-current-first').session, 'placeholder')).map((r) => r.name)).toEqual(['One']);
  });

  it('auto-merges a deletion the other side did not touch', () => {
    const s = session(book(s1, s2), book(s1, s2), book(s1), true);
    expect(s.diff.conflicts).toEqual([expect.objectContaining({ kind: 'incoming-only', autoMergeable: true })]);
    expect(merged(buildResult(s, 'placeholder')).map((r) => r.name)).toEqual(['One']);
  });

  it('pairs sheets both sides added by name, then by ID', () => {
    const sameName = session(book(s1), book(s1, sheet('New', 5, [['A'], [1]])), book(s1, sheet('New', 6, [['A'], [2]])));
    expect(sameName.diff.sheets.map((x) => x.key)).toEqual(['b1', 'c5']);
    expect(sameName.diff.conflicts.map((c) => [c.scope, c.kind])).toEqual([['rows', 'both-added']]);
    const sameId = session(book(s1), book(s1, sheet('Left', 7, [['A']])), book(s1, sheet('Right', 7, [['A']])));
    expect(sameId.diff.conflicts.map((c) => [c.scope, c.kind, c.identical])).toEqual([
      ['sheet', 'both-added', false],
      ['rows', 'both-added', true],
    ]);
    expect(resultSheet(resolve(sameId, ['sheet:c7'], 'incoming').session, 'Right').rows).toHaveLength(1);
  });

  it('orders sheets only incoming has after their incoming neighbour', () => {
    const s = session(book(s1, s2), book(s1, s2), book(sheet('First', 9, [['A']]), s1, s2));
    expect(s.diff.sheets.map((x) => x.name)).toEqual(['First', 'One', 'Two']);
  });

  it('blocks a result with two sheets of the same name', () => {
    const s = session(book(s1, s2), book(sheet('X', 1, [['A'], [1]]), s2), book(s1, sheet('X', 2, [['A'], [2]])));
    const resolved = resolve(applyToScope(s, 'workbook', 'current').session, ['sheet:b2'], 'incoming').session;
    expect(acceptMergeCheck(resolved)).toMatchObject({ ok: false, unresolved: 0, blockers: [{ code: 'duplicate-sheet-name', sheet: 'X' }] });
    expect((s.diff.conflicts[0] as SheetConflict).current).toBe('renamed');
  });
});

describe('file-level conflicts and invalid input', () => {
  const wb = book(sheet('S', 1, [['A'], [1]]));

  it('treats an untouched workbook deleted by current as one-sided', () => {
    const s = session(wb, undefined, wb, true);
    expect(s.diff.file).toMatchObject({ kind: 'current-only', deletedBy: 'current', autoMergeable: true });
    expect(buildResult(s, 'placeholder')).toEqual({ kind: 'delete' });
    expect(buildResult(revert(s, ['file']).session, 'current')).toEqual({ kind: 'delete' });
    expect(buildResult(resolve(s, ['file'], 'incoming').session, 'current')).toEqual({ kind: 'keep', side: 'incoming' });
  });

  it('detects changes in renamed, added or reordered sheets', () => {
    const other = sheet('T', 2, [['A']]);
    expect(diffWorkbook(book(sheet('S', 1, [['A'], [1]]), other), book(other, sheet('S', 1, [['A'], [1]])), undefined).file?.kind).toBe('delete-vs-modify');
    expect(diffWorkbook(wb, book(sheet('S', 1, [['A'], [1], [2]])), undefined).file?.kind).toBe('delete-vs-modify');
    expect(diffWorkbook(wb, book(sheet('S', 1, [['A', 'B'], [1]])), undefined).file?.kind).toBe('delete-vs-modify');
    expect(diffWorkbook(wb, book(sheet('S', 1, [['A'], [9]])), undefined).file?.kind).toBe('delete-vs-modify');
    expect(diffWorkbook(wb, book(sheet('S', 1, [['A'], [1]]), other), undefined).file?.kind).toBe('delete-vs-modify');
  });

  it('rejects combinations git cannot produce', () => {
    expect(() => diffWorkbook(undefined, wb, undefined)).toThrow(expect.objectContaining({ code: 'EMR0100' }) as Error);
    expect(() => diffWorkbook(wb, undefined, undefined)).toThrow(ExcelMergeError);
  });
});
