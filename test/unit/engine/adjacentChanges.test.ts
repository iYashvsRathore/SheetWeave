import { describe, expect, it } from 'vitest';
import { applyToScope, resolve, unresolvedCount, type RowHunk } from '../../../src/engine';
import { book, resultSheet, session, sheet, table } from './helpers';

const hunksOf = (s: ReturnType<typeof session>): RowHunk[] => s.diff.conflicts.filter((c): c is RowHunk => c.scope === 'rows');
const wb = (rows: string[][]) => book(sheet('Data', 1, rows));
const HEADER = ['Id', 'Name'];

describe('a change next to an insertion by the other side', () => {
  // Current edits the last row; incoming leaves it alone and appends rows below it.
  const base = wb([HEADER, ['1', 'one'], ['2', 'two']]);
  const current = wb([HEADER, ['1', 'one'], ['2', 'TWO']]);
  const incoming = wb([HEADER, ['1', 'one'], ['2', 'two'], ['3', 'three'], ['4', 'four']]);
  const s = session(base, current, incoming);

  it('is two one-sided hunks, not one that duplicates the edited row', () => {
    expect(hunksOf(s).map((h) => [h.kind, h.base])).toEqual([
      ['current-only', { start: 2, end: 3 }],
      ['incoming-only', { start: 3, end: 3 }],
    ]);
    expect(unresolvedCount(s)).toBe(2);
  });

  it('keeps the edited row once and the appended rows', () => {
    const [edit, append] = hunksOf(s) as [RowHunk, RowHunk];
    const next = resolve(resolve(s, [edit.id], 'current').session, [append.id], 'incoming').session;
    expect(table(resultSheet(next, 'Data'))).toEqual([HEADER, ['1', 'one'], ['2', 'TWO'], ['3', 'three'], ['4', 'four']]);
  });

  it('Accept Current everywhere reproduces current, Accept Incoming reproduces incoming', () => {
    expect(table(resultSheet(applyToScope(s, 'workbook', 'current').session, 'Data'))).toEqual([HEADER, ['1', 'one'], ['2', 'TWO']]);
    expect(table(resultSheet(applyToScope(s, 'workbook', 'incoming').session, 'Data'))).toEqual([HEADER, ['1', 'one'], ['2', 'two'], ['3', 'three'], ['4', 'four']]);
  });

  it('merges both automatically when one-sided changes are auto-merged', () => {
    const auto = session(base, current, incoming, true);
    expect(unresolvedCount(auto)).toBe(0);
    expect(table(resultSheet(auto, 'Data'))).toEqual([HEADER, ['1', 'one'], ['2', 'TWO'], ['3', 'three'], ['4', 'four']]);
  });

  it('also separates an insertion above an edited row, and a deletion next to an insertion', () => {
    const above = session(base, wb([HEADER, ['1', 'one'], ['2', 'TWO']]), wb([HEADER, ['0', 'zero'], ['1', 'one'], ['2', 'two']]));
    expect(hunksOf(above).map((h) => h.kind)).toEqual(['incoming-only', 'current-only']);
    const deleted = session(base, wb([HEADER, ['1', 'one']]), incoming);
    expect(hunksOf(deleted).map((h) => h.kind)).toEqual(['current-only', 'incoming-only']);
  });
});

describe('insertions on both sides at the same place stay together', () => {
  it('keeps one both-added hunk when current also edits the last row and appends', () => {
    const base = wb([HEADER, ['1', 'one'], ['2', 'two']]);
    const current = wb([HEADER, ['1', 'one'], ['2', 'TWO'], ['5', 'five']]);
    const incoming = wb([HEADER, ['1', 'one'], ['2', 'two'], ['3', 'three']]);
    const hunks = hunksOf(session(base, current, incoming));
    expect(hunks).toHaveLength(1);
    expect(hunks[0]).toMatchObject({ kind: 'both-modified', base: { start: 2, end: 3 } });
  });

  it('still reports two appends as one both-added hunk', () => {
    const base = wb([HEADER, ['1', 'one']]);
    const hunks = hunksOf(session(base, wb([HEADER, ['1', 'one'], ['2', 'a']]), wb([HEADER, ['1', 'one'], ['3', 'b']])));
    expect(hunks.map((h) => [h.kind, h.base])).toEqual([['both-added', { start: 2, end: 2 }]]);
  });
});
