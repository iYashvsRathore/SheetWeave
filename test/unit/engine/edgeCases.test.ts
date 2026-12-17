import { describe, expect, it } from 'vitest';
import {
  acceptMergeCheck,
  applyToScope,
  buildResult,
  createSession,
  diffWorkbook,
  previewResolution,
  resolve,
  statesOf,
  unresolvedCount,
  type ColumnConflict,
  type MergeSession,
  type RowHunk,
  type SheetConflict,
  type WorkbookModel,
} from '../../../src/engine';
import { readWorkbook } from '../../../src/ooxml';
import { buildScenarioFiles, scenarioById } from '../../fixtures/generator/index';
import { scenarioModels } from './fixtureModel';
import { merged, resultSheet, session, table, versionTable } from './helpers';

function scenarioSession(id: string, autoMergeOneSided = false): MergeSession {
  const m = scenarioModels(id);
  return session(m.base, m.current, m.incoming, autoMergeOneSided);
}

const rowHunks = (s: MergeSession): RowHunk[] => s.diff.conflicts.filter((c): c is RowHunk => c.scope === 'rows');
const firstColumn = (rows: string[][]): string[] => rows.map((r) => r[0] ?? '');

describe('same cell edited on both sides', () => {
  const s = scenarioSession('same-cell');
  const [hunk] = rowHunks(s) as [RowHunk];

  it('is one both-modified hunk on the Marketing row, column Q3', () => {
    expect(rowHunks(s)).toHaveLength(1);
    expect(hunk).toMatchObject({ kind: 'both-modified', base: { start: 4, end: 5 }, identical: false, duplicatedRows: 1 });
    expect(hunk.currentRows[0]?.changedColumns).toEqual([3]);
    expect(hunk.incomingRows[0]?.changedColumns).toEqual([3]);
  });

  it.each([
    ['incoming', ['48000']],
    ['current', ['52000']],
    ['combination-current-first', ['52000', '48000']],
  ] as const)('%s keeps %j', (action, values) => {
    const rows = table(resultSheet(resolve(s, [hunk.id], action).session, 'Budget'));
    expect(rows.filter((r) => r[0] === 'Marketing').map((r) => r[3])).toEqual(values);
  });

  it('is never auto-merged', () => {
    expect(unresolvedCount(scenarioSession('same-cell', true))).toBe(1);
  });
});

describe('delete versus edit', () => {
  const s = scenarioSession('delete-vs-edit');

  it('gives one delete-vs-modify hunk per row', () => {
    const hunks = rowHunks(s);
    expect(hunks.map((h) => [h.kind, h.baseRows])).toEqual([
      ['delete-vs-modify', [{ row: 7, current: 'deleted', incoming: 'modified' }]],
      ['delete-vs-modify', [{ row: 11, current: 'modified', incoming: 'deleted' }]],
    ]);
  });

  it('keeps the edit or the deletion as chosen', () => {
    const [h1, h2] = rowHunks(s) as [RowHunk, RowHunk];
    const keepEdits = resolve(resolve(s, [h1.id], 'incoming').session, [h2.id], 'current').session;
    const rows = table(resultSheet(keepEdits, 'Inventory'));
    expect(rows.find((r) => r[0] === 'SKU-0007')?.[2]).toBe('999');
    expect(rows.find((r) => r[0] === 'SKU-0011')?.[3]).toBe('Aisle 12');
    const deleteBoth = resolve(resolve(s, [h1.id], 'current').session, [h2.id], 'incoming').session;
    expect(firstColumn(table(resultSheet(deleteBoth, 'Inventory')))).not.toEqual(expect.arrayContaining(['SKU-0007']));
    expect(firstColumn(table(resultSheet(deleteBoth, 'Inventory')))).toHaveLength(14);
  });

  it('keeps delete-vs-modify unresolved with autoMergeOneSided', () => {
    expect(unresolvedCount(scenarioSession('delete-vs-edit', true))).toBe(2);
  });
});

describe('renamed, added and deleted sheets', () => {
  const s = scenarioSession('renamed-sheet');
  const sheetConflicts = s.diff.conflicts.filter((c): c is SheetConflict => c.scope === 'sheet');

  it('matches sheets by ID and reports sheet-level conflicts', () => {
    expect(s.diff.sheets.map((x) => [x.key, x.names])).toEqual([
      ['b1', { base: 'Q3', current: 'Q3 Final', incoming: 'Q3' }],
      ['b2', { base: 'Notes', current: 'Comments', incoming: 'Remarks' }],
      ['b3', { base: 'Archive', incoming: 'Archive' }],
      ['i4', { incoming: 'Q4' }],
    ]);
    expect(sheetConflicts.map((c) => [c.sheetKey, c.kind, c.current, c.incoming])).toEqual([
      ['b1', 'current-only', 'renamed', 'unchanged'],
      ['b2', 'both-modified', 'renamed', 'renamed'],
      ['b3', 'delete-vs-modify', 'deleted', 'unchanged'],
      ['i4', 'incoming-only', 'absent', 'added'],
    ]);
    expect(rowHunks(s).map((h) => [h.sheetKey, h.kind])).toEqual([
      ['b1', 'incoming-only'],
      ['b1', 'incoming-only'],
    ]);
  });

  it('applies names and presence per action', () => {
    const names = (action: 'incoming' | 'current' | 'combination-incoming-first' | 'combination-current-first'): string[] =>
      merged(buildResult(applyToScope(s, 'workbook', action).session, 'placeholder')).map((r) => r.name);
    expect(names('incoming')).toEqual(['Q3', 'Remarks', 'Archive', 'Q4']);
    expect(names('current')).toEqual(['Q3 Final', 'Comments']);
    expect(names('combination-incoming-first')).toEqual(['Q3', 'Remarks', 'Archive', 'Q4']);
    expect(names('combination-current-first')).toEqual(['Q3 Final', 'Comments', 'Archive', 'Q4']);
  });

  it('keeps the edited Archive sheet from incoming', () => {
    const kept = applyToScope(s, 'workbook', 'incoming').session;
    expect(table(resultSheet(kept, 'Archive'))).toEqual([
      ['Year', 'Revenue'],
      ['2024', '51000'],
      ['2025', '57000'],
    ]);
    expect(table(resultSheet(kept, 'Q3'))).toEqual([
      ['Week', 'Revenue'],
      ['W27', '1200'],
      ['W28', '1400'],
      ['W29', '1100'],
      ['W30', '1250'],
    ]);
  });

  it('auto-merges only the one-sided sheet changes', () => {
    const auto = scenarioSession('renamed-sheet', true);
    expect(s.diff.conflicts.filter((c) => (statesOf(auto).get(c.id)?.status ?? '') === 'unresolved').map((c) => c.id)).toEqual(['sheet:b2', 'sheet:b3']);
  });

  it('counts sheets kept and discarded in previews', () => {
    expect(previewResolution(s, sheetConflicts.map((c) => c.id), 'current')).toMatchObject({ sheetsKept: 2, sheetsDiscarded: 2 });
  });
});

describe('inserted column', () => {
  const s = scenarioSession('inserted-column');
  const column = s.diff.conflicts.find((c): c is ColumnConflict => c.scope === 'column') as ColumnConflict;

  it('matches columns by header, so only the real row changes are hunks', () => {
    expect(column).toMatchObject({ kind: 'incoming-only', header: 'Department', current: 'absent', incoming: 'added', autoMergeable: true });
    expect(rowHunks(s).map((h) => [h.kind, h.base])).toEqual([
      ['current-only', { start: 4, end: 5 }],
      ['current-only', { start: 11, end: 11 }],
    ]);
    expect(s.diff.sheets[0]?.columns.map((c) => c.header)).toEqual(['ID', 'Name', 'Department', 'Salary']);
  });

  it('keeps the new column and the current edits together', () => {
    let next = resolve(s, [column.id], 'incoming').session;
    next = applyToScope(next, 'workbook', 'current').session;
    const rows = table(resultSheet(next, 'Staff'));
    expect(rows[0]).toEqual(['ID', 'Name', 'Department', 'Salary']);
    expect(rows[4]).toEqual(['4', 'Omar', 'HR', '61000']);
    expect(rows[11]).toEqual(['11', 'Ana', '', '45000']);
    expect(rows[1]).toEqual(['1', 'Ira', 'Sales', '40000']);
  });

  it('drops the column with Accept Current', () => {
    const next = applyToScope(s, 'workbook', 'current').session;
    expect(table(resultSheet(next, 'Staff'))[0]).toEqual(['ID', 'Name', 'Salary']);
    expect(previewResolution(s, [column.id], 'current')).toMatchObject({ columnsKept: 0, columnsDiscarded: 1 });
    expect(previewResolution(s, [column.id], 'combination-current-first')).toMatchObject({ columnsKept: 1, columnsDiscarded: 0 });
  });
});

describe('duplicate rows', () => {
  const s = scenarioSession('duplicate-rows');
  const logins = (x: MergeSession): number => table(resultSheet(x, 'Log')).filter((r) => r[1] === 'Login').length;

  it('keeps every copy of identical rows', () => {
    expect(rowHunks(s).map((h) => [h.kind, h.base])).toEqual([
      ['incoming-only', { start: 2, end: 4 }],
      ['current-only', { start: 7, end: 7 }],
    ]);
    expect(logins(applyToScope(s, 'workbook', 'current').session)).toBe(4);
    expect(logins(applyToScope(s, 'workbook', 'incoming').session)).toBe(2);
    const [h1, h2] = rowHunks(s) as [RowHunk, RowHunk];
    const both = resolve(resolve(s, [h1.id], 'incoming').session, [h2.id], 'current').session;
    expect(logins(both)).toBe(3);
    expect(table(resultSheet(both, 'Log'))).toHaveLength(7);
  });
});

describe('add/add without a base', () => {
  const s = scenarioSession('add-add');
  const [hunk] = rowHunks(s) as [RowHunk];

  it('is one both-added hunk whose identical rows are marked', () => {
    expect(s.diff.hasBase).toBe(false);
    expect(hunk).toMatchObject({ kind: 'both-added', autoMergeable: false, current: { start: 0, end: 4 }, incoming: { start: 0, end: 5 } });
    expect(hunk.sameOnBoth).toEqual([
      [0, 0],
      [1, 1],
    ]);
    expect(hunk.currentRows.map((r) => r.sameOnBoth)).toEqual([true, true, false, false]);
  });

  it('includes identical rows once under Accept Combination', () => {
    const rows = table(resultSheet(resolve(s, [hunk.id], 'combination-incoming-first').session, 'Plan'));
    expect(firstColumn(rows)).toEqual(['Task', 'Kick-off', 'Vendors', 'Launch', 'Review', 'Budget', 'Hiring']);
    expect(previewResolution(s, [hunk.id], 'combination-incoming-first')).toMatchObject({ rowsKept: 7, rowsDiscarded: 0, duplicatedRows: 0 });
  });

  it('is never auto-merged', () => {
    expect(unresolvedCount(scenarioSession('add-add', true))).toBe(1);
  });
});

describe('modify/delete', () => {
  const s = scenarioSession('modify-delete');

  it('is one file-level delete-vs-modify conflict', () => {
    expect(s.diff.conflicts).toEqual([expect.objectContaining({ scope: 'file', kind: 'delete-vs-modify', deletedBy: 'incoming', autoMergeable: false })]);
    expect(unresolvedCount(scenarioSession('modify-delete', true))).toBe(1);
  });

  it('deletes or keeps the file', () => {
    expect(buildResult(resolve(s, ['file'], 'incoming').session, 'placeholder')).toEqual({ kind: 'delete' });
    expect(buildResult(resolve(s, ['file'], 'current').session, 'placeholder')).toEqual({ kind: 'keep', side: 'current' });
    expect(buildResult(resolve(s, ['file'], 'combination-incoming-first').session, 'placeholder')).toEqual({ kind: 'keep', side: 'current' });
    expect(acceptMergeCheck(s).ok).toBe(false);
  });
});

describe('workbook with chart, pivot table and macros', () => {
  const s = scenarioSession('rich-features');
  const key = (name: string): string => s.diff.sheets.find((x) => x.name === name)?.key ?? '';

  it('compares formulas, not cached results', () => {
    // Every SUMIF result on Summary changes on both sides, but the formulas do not.
    expect(rowHunks(s).filter((h) => h.sheetKey === key('Summary'))).toEqual([]);
    expect(rowHunks(s).filter((h) => h.sheetKey === key('Customers'))).toEqual([]);
  });

  it('finds the incoming edit and both appends on Orders, with shared formulas equal to explicit ones', () => {
    const orders = rowHunks(s).filter((h) => h.sheetKey === key('Orders'));
    expect(orders.map((h) => [h.kind, h.base])).toEqual([
      ['incoming-only', { start: 5, end: 6 }],
      ['both-added', { start: 101, end: 101 }],
    ]);
    expect(orders[0]?.incomingRows[0]?.changedColumns).toEqual([3]);
  });

  it('reports the rendered pivot values as incoming-only hunks', () => {
    expect(rowHunks(s).filter((h) => h.sheetKey === key('Pivot')).every((h) => h.kind === 'incoming-only')).toBe(true);
  });

  it('keeps formulas of combined rows', () => {
    const next = applyToScope(s, 'workbook', 'combination-current-first').session;
    const orders = resultSheet(next, 'Orders');
    expect(orders.rows).toHaveLength(1 + 100 + 1 + 5 + 3);
    expect(orders.cell(102, 4)?.formula).toBe('ROUND(D102*0.2,2)');
    expect(orders.cell(2, 4)?.formula).toBe('ROUND(D3*0.2,2)');
  });
});

describe('accepting one side everywhere reproduces that side', () => {
  const trim = (rows: string[][]): string[][] =>
    rows.map((r) => {
      const out = [...r];
      while (out.length > 0 && out[out.length - 1] === '') {
        out.pop();
      }
      return out;
    });
  const ids = ['acceptance-append', 'three-sheets', 'multi-hunk', 'multi-hunk-overlap', 'multi-hunk-insert', 'same-cell', 'delete-vs-edit', 'renamed-sheet', 'inserted-column', 'duplicate-rows', 'add-add', 'rich-features'];
  it.each(ids)('%s', (id) => {
    const m = scenarioModels(id);
    for (const side of ['current', 'incoming'] as const) {
      const s = applyToScope(scenarioSession(id), 'workbook', side).session;
      const sheets = merged(buildResult(s, 'placeholder'));
      const model = m[side];
      expect(sheets.map((x) => x.name).sort()).toEqual(model?.sheets.map((x) => x.name).sort());
      for (const result of sheets) {
        // Formula cells compare by formula: cached results come from whichever side supplied the row.
        expect(trim(table(result, true))).toEqual(trim(versionTable(model, result.name, true)));
      }
    }
  });
});

describe('50,000 rows', () => {
  it('diffs within the time budget and finds every hunk', { timeout: 180_000 }, () => {
    // The production reader is much faster than the test-only one, so the test spends its time diffing.
    const files = buildScenarioFiles(scenarioById('large-50k'));
    const read = (bytes: Uint8Array | undefined): WorkbookModel | undefined => (bytes === undefined ? undefined : readWorkbook(bytes).model);
    const m = { base: read(files.base), current: read(files.current), incoming: read(files.incoming) };
    const started = performance.now();
    const diff = diffWorkbook(m.base, m.current, m.incoming);
    const elapsed = performance.now() - started;
    const hunks = diff.conflicts.filter((c): c is RowHunk => c.scope === 'rows');
    const count = (kind: string): number => hunks.filter((h) => h.kind === kind).length;
    // Current edits data rows i ≡ 999 (mod 1000); incoming edits i ≡ 1499 (mod 1500) and deletes
    // i ≡ 2500 (mod 5000); both append. Edits on the same row (i ≡ 2999 mod 3000) are 16
    // both-modified hunks; the last current edit touches the appends (one more). Three deletions
    // (7500, 22500, 37500) directly follow an incoming edit and share its hunk.
    expect(hunks).toHaveLength(74);
    expect([count('current-only'), count('incoming-only'), count('both-modified')]).toEqual([33, 24, 17]);
    // About 0.6 s on an idle developer machine; the budget leaves room for loaded CI runners.
    expect(elapsed).toBeLessThan(20_000);
    // Accepting incoming everywhere reproduces the incoming sheet row for row.
    const all = applyToScope(createSession(diff, { autoMergeOneSided: false }), 'workbook', 'incoming').session;
    expect(resultSheet(all, 'Data').rows).toHaveLength(50_291);
    console.warn(`large-50k diff: ${Math.round(elapsed)} ms`);
  });
});
