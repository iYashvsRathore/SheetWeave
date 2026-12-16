import { describe, expect, it } from 'vitest';
import {
  acceptMergeCheck,
  ACTIONS,
  applyToScope,
  fillerRows,
  previewResolution,
  resolve,
  statesOf,
  unresolvedCount,
  type Action,
  type MergeSession,
  type RowHunk,
} from '../../../src/engine';
import { scenarioModels } from './fixtureModel';
import { resultSheet, session, table, versionTable } from './helpers';

function scenarioSession(id: string, autoMergeOneSided = false): MergeSession {
  const m = scenarioModels(id);
  return session(m.base, m.current, m.incoming, autoMergeOneSided);
}

const rowHunks = (s: MergeSession): RowHunk[] => s.diff.conflicts.filter((c): c is RowHunk => c.scope === 'rows');
const ids = (rows: string[][]): string[] => rows.map((r) => r[0] ?? '');

describe('scenario 1: both sides append', () => {
  const s = scenarioSession('acceptance-append');
  const [hunk] = rowHunks(s);

  it('is one both-added hunk after base row 100', () => {
    expect(s.diff.conflicts).toHaveLength(1);
    expect(hunk).toMatchObject({ kind: 'both-added', base: { start: 101, end: 101 }, current: { start: 101, end: 121 }, incoming: { start: 101, end: 111 } });
    expect(hunk?.duplicatedRows).toBe(0);
  });

  const incoming = Array.from({ length: 10 }, (_, i) => `ORD-${2101 + i}`);
  const current = Array.from({ length: 20 }, (_, i) => `ORD-${3101 + i}`);
  it.each<[Action, number, string[]]>([
    ['incoming', 110, incoming],
    ['current', 120, current],
    ['combination-incoming-first', 130, [...incoming, ...current]],
    ['combination-current-first', 130, [...current, ...incoming]],
  ])('%s gives %i data rows in the right order', (action, dataRows, after100) => {
    const resolved = resolve(s, [(hunk as RowHunk).id], action).session;
    const rows = table(resultSheet(resolved, 'Orders'));
    expect(rows.length - 1).toBe(dataRows);
    expect(ids(rows.slice(1, 101))).toEqual(Array.from({ length: 100 }, (_, i) => `ORD-${1001 + i}`));
    expect(ids(rows.slice(101))).toEqual(after100);
    expect(acceptMergeCheck(resolved).ok).toBe(true);
  });

  it('does not warn about duplicates when combining added rows', () => {
    expect(previewResolution(s, [(hunk as RowHunk).id], 'combination-incoming-first')).toMatchObject({ duplicatedRows: 0, rowsKept: 30, rowsDiscarded: 0 });
  });
});

describe('scenario 2: several hunks on one sheet', () => {
  const m = scenarioModels('multi-hunk');
  const base = versionTable(m.base, 'Ledger');
  const current = versionTable(m.current, 'Ledger');
  const incoming = versionTable(m.incoming, 'Ledger');
  const rowsOf = (t: string[][], from: number, to: number): string[][] => t.slice(from, to + 1);

  it('produces four one-sided hunks', () => {
    const s = scenarioSession('multi-hunk');
    expect(rowHunks(s).map((h) => [h.kind, h.base.start, h.base.end - 1])).toEqual([
      ['incoming-only', 10, 20],
      ['current-only', 30, 40],
      ['incoming-only', 50, 70],
      ['current-only', 80, 95],
    ]);
    expect(unresolvedCount(s)).toBe(4);
    expect(s.diff.conflicts.map((c) => `${c.ordinal}/${c.total}`)).toEqual(['1/4', '2/4', '3/4', '4/4']);
  });

  it('autoMergeOneSided off: H1 Incoming, H2 Current, H3 Current, H4 Incoming', () => {
    let s = scenarioSession('multi-hunk');
    const [h1, h2, h3, h4] = rowHunks(s).map((h) => h.id) as [string, string, string, string];
    const choices: [string, Action][] = [
      [h1, 'incoming'],
      [h2, 'current'],
      [h3, 'current'],
      [h4, 'incoming'],
    ];
    for (const [id, action] of choices) {
      expect(acceptMergeCheck(s).ok).toBe(false);
      const others = new Map([...statesOf(s)].filter(([k]) => k !== id));
      s = resolve(s, [id], action).session;
      // Resolving one hunk never changes another.
      for (const [k, state] of others) {
        expect(statesOf(s).get(k)).toEqual(state);
      }
    }
    expect(acceptMergeCheck(s)).toEqual({ ok: true, unresolved: 0, blockers: [] });
    const result = table(resultSheet(s, 'Ledger'));
    expect(result).toHaveLength(101);
    expect(rowsOf(result, 10, 20)).toEqual(rowsOf(incoming, 10, 20));
    expect(rowsOf(result, 30, 40)).toEqual(rowsOf(current, 30, 40));
    expect(rowsOf(result, 50, 70)).toEqual(rowsOf(base, 50, 70));
    expect(rowsOf(result, 80, 95)).toEqual(rowsOf(base, 80, 95));
    expect(rowsOf(result, 21, 29)).toEqual(rowsOf(base, 21, 29));
  });

  it('autoMergeOneSided off: H1 Combination (Incoming First), H2–H4 Accept Incoming gives 111 rows and warns for H1', () => {
    let s = scenarioSession('multi-hunk');
    const [h1, ...rest] = rowHunks(s).map((h) => h.id) as [string, ...string[]];
    expect(previewResolution(s, [h1], 'combination-incoming-first')).toMatchObject({ duplicatedRows: 11, rowsKept: 22, rowsDiscarded: 0 });
    expect(previewResolution(s, [h1], 'incoming')).toMatchObject({ duplicatedRows: 0, rowsKept: 11, rowsDiscarded: 11 });
    s = resolve(s, [h1], 'combination-incoming-first').session;
    s = resolve(s, rest, 'incoming').session;
    const result = table(resultSheet(s, 'Ledger'));
    expect(result.length - 1).toBe(111);
    expect(result.slice(10, 32)).toEqual([...rowsOf(incoming, 10, 20), ...rowsOf(base, 10, 20)]);
  });

  it('autoMergeOneSided on: nothing unresolved, four auto-merged hunks listed', () => {
    const s = scenarioSession('multi-hunk', true);
    expect(unresolvedCount(s)).toBe(0);
    expect([...statesOf(s).values()]).toEqual([
      { status: 'auto-merged', action: 'incoming' },
      { status: 'auto-merged', action: 'current' },
      { status: 'auto-merged', action: 'incoming' },
      { status: 'auto-merged', action: 'current' },
    ]);
    expect(acceptMergeCheck(s).ok).toBe(true);
    const result = table(resultSheet(s, 'Ledger'));
    expect(rowsOf(result, 10, 20)).toEqual(rowsOf(incoming, 10, 20));
    expect(rowsOf(result, 30, 40)).toEqual(rowsOf(current, 30, 40));
    expect(rowsOf(result, 50, 70)).toEqual(rowsOf(incoming, 50, 70));
    expect(rowsOf(result, 80, 95)).toEqual(rowsOf(current, 80, 95));
  });

  it('autoMergeOneSided on: changing H3 to Accept Current leaves H1, H2 and H4 alone', () => {
    const s = scenarioSession('multi-hunk', true);
    const [h1, h2, h3, h4] = rowHunks(s).map((h) => h.id) as [string, string, string, string];
    const next = resolve(s, [h3], 'current').session;
    for (const id of [h1, h2, h4]) {
      expect(statesOf(next).get(id)).toEqual(statesOf(s).get(id));
    }
    expect(statesOf(next).get(h3)).toEqual({ status: 'resolved', action: 'current' });
    const result = table(resultSheet(next, 'Ledger'));
    expect(rowsOf(result, 10, 20)).toEqual(rowsOf(incoming, 10, 20));
    expect(rowsOf(result, 30, 40)).toEqual(rowsOf(current, 30, 40));
    expect(rowsOf(result, 50, 70)).toEqual(rowsOf(base, 50, 70));
    expect(rowsOf(result, 80, 95)).toEqual(rowsOf(current, 80, 95));
  });

  it('variant: overlapping edits form one both-modified hunk over base 10–25', () => {
    const s = scenarioSession('multi-hunk-overlap');
    const hunks = rowHunks(s);
    expect(hunks.map((h) => [h.kind, h.base.start, h.base.end - 1])).toEqual([['both-modified', 10, 25]]);
    const hunk = hunks[0] as RowHunk;
    expect(hunk.baseRows.filter((r) => r.current === 'modified' && r.incoming === 'modified').map((r) => r.row)).toEqual([15, 16, 17, 18, 19, 20]);
    expect(hunk.currentRows.find((r) => r.row === 10)).toMatchObject({ status: 'unchanged' });
    expect(hunk.incomingRows.find((r) => r.row === 25)).toMatchObject({ status: 'unchanged' });
    expect(hunk.incomingRows.find((r) => r.row === 10)).toMatchObject({ status: 'modified', changedColumns: [2] });
    expect(hunk.currentRows.find((r) => r.row === 25)).toMatchObject({ status: 'modified', changedColumns: [3] });
    expect(hunk.duplicatedRows).toBe(16);
    expect(scenarioSession('multi-hunk-overlap', true).diff.conflicts.every((c) => !c.autoMergeable)).toBe(true);
  });

  it('variant: insertions give two hunks with per-side row numbers and filler rows', () => {
    const s = scenarioSession('multi-hunk-insert');
    const [h1, h2] = rowHunks(s) as [RowHunk, RowHunk];
    expect(h1).toMatchObject({ kind: 'incoming-only', base: { start: 21, end: 21 }, incoming: { start: 21, end: 26 }, current: { start: 21, end: 21 } });
    expect(h2).toMatchObject({ kind: 'current-only', base: { start: 61, end: 61 }, current: { start: 61, end: 64 }, incoming: { start: 66, end: 66 } });
    expect([fillerRows(h1, 'current'), fillerRows(h1, 'incoming'), fillerRows(h2, 'current'), fillerRows(h2, 'incoming')]).toEqual([5, 0, 0, 3]);
    expect(s.diff.sheets[0]?.segments).toEqual([
      { kind: 'unchanged', base: { start: 0, end: 21 }, current: { start: 0, end: 21 }, incoming: { start: 0, end: 21 } },
      { kind: 'hunk', hunkId: h1.id },
      { kind: 'unchanged', base: { start: 21, end: 61 }, current: { start: 21, end: 61 }, incoming: { start: 26, end: 66 } },
      { kind: 'hunk', hunkId: h2.id },
      { kind: 'unchanged', base: { start: 61, end: 101 }, current: { start: 64, end: 104 }, incoming: { start: 66, end: 106 } },
    ]);
    const both = applyToScope(s, 'workbook', 'combination-incoming-first').session;
    const result = ids(table(resultSheet(both, 'Ledger')));
    expect(result).toHaveLength(109);
    expect(result.slice(21, 26)).toEqual(['INC-01', 'INC-02', 'INC-03', 'INC-04', 'INC-05']);
    expect(result.slice(66, 69)).toEqual(['CUR-01', 'CUR-02', 'CUR-03']);
  });
});

describe('scenario 3: sales-report.xlsx', () => {
  const s = scenarioSession('three-sheets');
  const bySheet = (key: string): RowHunk[] => rowHunks(s).filter((h) => h.sheetKey === key);
  const sheetKey = (name: string): string => s.diff.sheets.find((x) => x.name === name)?.key ?? '';
  const customerIds = (hunk: RowHunk): string[] => {
    const sheetDiff = s.diff.sheets.find((x) => x.key === hunk.sheetKey);
    return hunk.baseRows.map((r) => {
      const c = sheetDiff?.rows.base?.[r.row]?.[0];
      return c?.value.type === 'string' ? c.value.value : '';
    });
  };

  it('has seven hunks with default settings', () => {
    expect(rowHunks(s)).toHaveLength(7);
    expect(s.diff.conflicts).toHaveLength(7);
    expect(unresolvedCount(s)).toBe(7);
  });

  it('Orders: one both-append hunk', () => {
    expect(bySheet(sheetKey('Orders')).map((h) => h.kind)).toEqual(['both-added']);
  });

  it('Customers: CUST-005 both, CUST-012 delete versus edit, CUST-020 incoming only, CUST-025 current only', () => {
    const hunks = bySheet(sheetKey('Customers'));
    expect(hunks.map((h) => [h.kind, customerIds(h)])).toEqual([
      ['both-modified', ['CUST-005']],
      ['delete-vs-modify', ['CUST-012']],
      ['incoming-only', ['CUST-020']],
      ['current-only', ['CUST-025']],
    ]);
    expect(hunks[0]?.currentRows[0]?.changedColumns).toEqual([3]);
    expect(hunks[1]?.baseRows[0]).toEqual({ row: 12, current: 'deleted', incoming: 'modified' });
    expect(unresolvedCount(s, { sheet: sheetKey('Customers') })).toBe(4);
  });

  it('Summary: both change the formulas; incoming changes the owner', () => {
    const [formulas, owner] = bySheet(sheetKey('Summary')) as [RowHunk, RowHunk];
    expect([formulas.kind, formulas.base]).toEqual(['both-modified', { start: 1, end: 3 }]);
    expect([owner.kind, owner.base]).toEqual(['incoming-only', { start: 4, end: 5 }]);
  });

  it('with autoMergeOneSided on, Orders 1, Customers 2 and Summary 1 remain', () => {
    const auto = scenarioSession('three-sheets', true);
    expect(['Orders', 'Customers', 'Summary'].map((name) => unresolvedCount(auto, { sheet: sheetKey(name) }))).toEqual([1, 2, 1]);
    expect(auto.diff.conflicts).toHaveLength(7);
  });

  it('applies all four actions to the whole workbook', () => {
    for (const action of ACTIONS) {
      const all = applyToScope(s, 'workbook', action).session;
      expect(unresolvedCount(all)).toBe(0);
      expect(acceptMergeCheck(all).ok).toBe(true);
    }
  });
});
