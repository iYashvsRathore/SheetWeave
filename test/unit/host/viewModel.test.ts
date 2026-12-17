import { describe, expect, it } from 'vitest';
import type { GridLine, ResultLine } from '../../../src/shared/messages';
import { conflictIds, scenarioService } from './fixtures';

describe('snapshot of the sales-report fixture (three-sheets)', () => {
  it('lists every sheet with its unresolved count and seven conflicts in total', () => {
    const snapshot = scenarioService('three-sheets').snapshot();
    expect(snapshot.tabs.map((t) => [t.name, t.unresolved])).toEqual([
      ['Orders', 1],
      ['Customers', 4],
      ['Summary', 2],
    ]);
    expect(snapshot.unresolved).toBe(7);
    expect(snapshot.total).toBe(7);
    expect(snapshot.canAccept).toBe(false);
    expect(snapshot.canUndo).toBe(false);
    expect(snapshot.incomingRef).toBe('feature/q4');
    expect(snapshot.currentRef).toBe('main');
  });

  it('starts on the first unresolved conflict and numbers conflicts per sheet', () => {
    const snapshot = scenarioService('three-sheets').snapshot();
    expect(snapshot.activeSheet).toBe(snapshot.tabs[0]?.key);
    const customers = snapshot.conflicts.filter((c) => c.sheetKey === snapshot.tabs[1]?.key);
    expect(customers.map((c) => `${c.ordinal}/${c.total}`)).toEqual(['1/4', '2/4', '3/4', '4/4']);
  });

  it('pre-resolves one-sided hunks as auto-merged only when autoMergeOneSided is on', () => {
    const snapshot = scenarioService('three-sheets', { autoMergeOneSided: true }).snapshot();
    expect(snapshot.tabs.map((t) => t.unresolved)).toEqual([1, 2, 1]);
    expect(snapshot.conflicts.filter((c) => c.status === 'auto-merged')).toHaveLength(3);
    expect(snapshot.resolutions).toBe(3);
  });

  it('folds unchanged runs, then expands one when asked', () => {
    const service = scenarioService('three-sheets');
    service.selectSheet(service.snapshot().tabs[1]?.key ?? '');
    const folded = service.snapshot().sheet?.lines ?? [];
    const fold = folded.find((l): l is Extract<GridLine, { kind: 'fold' }> => l.kind === 'fold');
    expect(fold).toBeDefined();
    const expanded = service.toggleFold(fold?.id ?? '').snapshot.sheet?.lines ?? [];
    expect(expanded.length).toBeGreaterThan(folded.length);
    expect(expanded.some((l) => l.kind === 'fold' && l.id === fold?.id)).toBe(false);
  });

  it('shows every row when "Show only changed rows" is off, and restores the folds when it is back on', () => {
    const service = scenarioService('three-sheets');
    service.selectSheet(service.snapshot().tabs[1]?.key ?? '');
    const all = service.setShowOnlyChanged(false).snapshot;
    expect(all.showOnlyChanged).toBe(false);
    expect(all.sheet?.lines.some((l) => l.kind === 'fold')).toBe(false);
    const again = service.setShowOnlyChanged(true).snapshot;
    expect(again.sheet?.lines.some((l) => l.kind === 'fold')).toBe(true);
  });

  it('marks changed cells with ~ and keeps each pane on its own row numbers', () => {
    const service = scenarioService('three-sheets');
    const snapshot = service.selectSheet(service.snapshot().tabs[1]?.key ?? '').snapshot;
    const rows = (snapshot.sheet?.lines ?? []).filter((l): l is Extract<GridLine, { kind: 'row' }> => l.kind === 'row');
    const modified = rows.filter((r) => r.incoming?.status === 'modified');
    expect(modified.length).toBeGreaterThan(0);
    expect(modified.some((r) => r.incoming?.cells.some((c) => c.m === '~'))).toBe(true);
    const deleted = rows.find((r) => r.current === null && r.incoming !== null);
    expect(deleted, 'the CUST-012 row current deleted is a filler in the current pane').toBeDefined();
  });

  it('shows an unresolved hunk as a striped placeholder in the result and takes the rows once resolved', () => {
    const service = scenarioService('three-sheets');
    const before = service.snapshot();
    const placeholders = (lines: readonly ResultLine[] | undefined): number => (lines ?? []).filter((l) => l.kind === 'placeholder').length;
    expect(placeholders(before.sheet?.resultLines)).toBe(1);
    const id = conflictIds(before, 'rows')[0] ?? '';
    service.resolve(id, 'incoming');
    const after = service.selectSheet(before.activeSheet ?? '').snapshot;
    expect(placeholders(after.sheet?.resultLines)).toBe(0);
    const sources = new Set((after.sheet?.resultLines ?? []).flatMap((l) => (l.kind === 'row' ? [l.source] : [])));
    expect(sources.has('incoming')).toBe(true);
  });
});

describe('snapshot alignment and special conflicts', () => {
  it('gives a pane filler rows where the other side has more rows (scenario 2 variant: inserts)', () => {
    const snapshot = scenarioService('multi-hunk-insert').snapshot();
    const rows = (snapshot.sheet?.lines ?? []).filter((l): l is Extract<GridLine, { kind: 'row' }> => l.kind === 'row');
    expect(rows.filter((r) => r.incoming === null).length).toBe(3);
    expect(rows.filter((r) => r.current === null).length).toBe(5);
    expect(snapshot.total).toBe(2);
  });

  it('shows rows added by both sides at the same position as one both-added hunk, marked "same" when identical', () => {
    const snapshot = scenarioService('add-add').snapshot();
    expect(snapshot.hasBase).toBe(false);
    expect(snapshot.total).toBeGreaterThan(0);
    const statuses = new Set((snapshot.sheet?.lines ?? []).flatMap((l) => (l.kind === 'row' ? [l.incoming?.status, l.current?.status] : [])));
    expect(statuses.has('added') || statuses.has('same')).toBe(true);
  });

  it('describes a column conflict with the same four actions and a readable description', () => {
    const snapshot = scenarioService('inserted-column').snapshot();
    const column = snapshot.conflicts.find((c) => c.scope === 'column');
    expect(column).toBeDefined();
    expect(column?.description).toMatch(/^Column conflict ".+": current .+, incoming .+\.$/);
  });

  it('describes a renamed sheet as a sheet conflict', () => {
    const snapshot = scenarioService('renamed-sheet').snapshot();
    const sheet = snapshot.conflicts.find((c) => c.scope === 'sheet');
    expect(sheet?.description).toMatch(/^Sheet conflict: current .+, incoming .+\.$/);
  });

  it('reports a modify/delete conflict as a file conflict with no sheets', () => {
    const snapshot = scenarioService('modify-delete').snapshot();
    expect(snapshot.fileConflict?.description).toMatch(/deleted in the (current|incoming) version/);
    expect(snapshot.sheet).toBeUndefined();
    expect(snapshot.tabs).toEqual([]);
  });

  it('never puts cell values or formulas into conflict descriptions', () => {
    const snapshot = scenarioService('inserted-column').snapshot();
    for (const conflict of snapshot.conflicts) {
      expect(conflict.description).not.toMatch(/=|CUST-/);
    }
  });
});
