import { mkdtemp, readFile, readdir, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import * as path from 'node:path';
import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import { describeBlockers } from '../../../src/host/mergeService';
import { makeTranslate } from '../../../src/shared/strings';
import { nodeFs, readWorkbook, sha256, type SaveFs } from '../../../src/ooxml';
import { ErrorCodes, ExcelMergeError } from '../../../src/shared/errors';
import { conflictIds, scenarioInputs, scenarioService } from './fixtures';

let dir: string;
beforeEach(async () => {
  dir = await mkdtemp(path.join(tmpdir(), 'emr-service-'));
});
afterEach(async () => {
  await rm(dir, { recursive: true, force: true });
});

function rowCount(bytes: Uint8Array): number {
  return readWorkbook(bytes).model.sheets[0]?.rows.length ?? 0;
}

function code(error: unknown): string | undefined {
  return error instanceof ExcelMergeError ? error.code : undefined;
}

describe('resolutions', () => {
  it('moves the selection to the next unresolved conflict after a resolution, across sheets', () => {
    const service = scenarioService('three-sheets');
    const first = service.snapshot();
    const id = first.selectedConflictId ?? '';
    const outcome = service.resolve(id, 'incoming');
    expect(outcome.changed).toBe(1);
    expect(outcome.snapshot.unresolved).toBe(6);
    expect(outcome.snapshot.selectedConflictId).not.toBe(id);
    expect(outcome.snapshot.activeSheet).toBe(outcome.snapshot.tabs[1]?.key);
    expect(outcome.snapshot.canUndo).toBe(true);
  });

  it('changes only the chosen conflict', () => {
    const service = scenarioService('three-sheets');
    const ids = conflictIds(service.snapshot());
    const after = service.resolve(ids[2] ?? '', 'current').snapshot;
    expect(after.conflicts.filter((c) => c.status !== 'unresolved').map((c) => c.id)).toEqual([ids[2]]);
    expect(after.conflicts.find((c) => c.id === ids[2])?.action).toBe('current');
  });

  it('applies an action to every unresolved conflict of the sheet only, leaving resolved ones alone', () => {
    const service = scenarioService('three-sheets');
    const customers = service.snapshot().tabs[1]?.key ?? '';
    service.selectSheet(customers);
    const ids = service.snapshot().conflicts.filter((c) => c.sheetKey === customers).map((c) => c.id);
    service.resolve(ids[0] ?? '', 'current');
    service.selectSheet(customers);
    expect(service.scopeIds('sheet')).toEqual(ids.slice(1));
    const outcome = service.applyScope('sheet', 'incoming');
    expect(outcome.changed).toBe(3);
    const snapshot = outcome.snapshot;
    expect(snapshot.conflicts.find((c) => c.id === ids[0])?.action).toBe('current');
    expect(snapshot.tabs.map((t) => t.unresolved)).toEqual([1, 0, 2]);
  });

  it('applies an action to the whole workbook, skipping auto-merged conflicts', () => {
    const service = scenarioService('three-sheets', { autoMergeOneSided: true });
    expect(service.scopeIds('workbook')).toHaveLength(4);
    const outcome = service.applyScope('workbook', 'current');
    expect(outcome.changed).toBe(4);
    expect(outcome.snapshot.unresolved).toBe(0);
    expect(outcome.snapshot.conflicts.filter((c) => c.status === 'auto-merged')).toHaveLength(3);
    expect(outcome.snapshot.canAccept).toBe(true);
  });

  it('reverts a resolved conflict, resets a sheet and the workbook, and counts resolutions for the prompt', () => {
    const service = scenarioService('three-sheets');
    service.applyScope('workbook', 'incoming');
    expect(service.resolutionsIn('workbook')).toBe(7);
    const customers = service.snapshot().tabs[1]?.key ?? '';
    service.selectSheet(customers);
    expect(service.resolutionsIn('sheet')).toBe(4);
    const id = conflictIds(service.snapshot())[0] ?? '';
    expect(service.revert(id).changed).toBe(1);
    service.selectSheet(customers);
    expect(service.reset('sheet').changed).toBe(4);
    const all = service.reset('workbook');
    expect(all.changed).toBe(2);
    expect(all.snapshot.unresolved).toBe(7);
    expect(service.reset('workbook').changed).toBe(0);
  });

  it('undoes and redoes, and a conflict reverted from auto-merged is unresolved', () => {
    const service = scenarioService('three-sheets', { autoMergeOneSided: true });
    const auto = service.snapshot().conflicts.find((c) => c.status === 'auto-merged');
    const reverted = service.revert(auto?.id ?? '').snapshot;
    expect(reverted.conflicts.find((c) => c.id === auto?.id)?.status).toBe('unresolved');
    expect(service.undo().snapshot.conflicts.find((c) => c.id === auto?.id)?.status).toBe('auto-merged');
    expect(service.redo().snapshot.conflicts.find((c) => c.id === auto?.id)?.status).toBe('unresolved');
  });

  it('navigates between conflicts across sheets and wraps around', () => {
    const service = scenarioService('three-sheets');
    const ids = conflictIds(service.snapshot());
    const seen: (string | undefined)[] = [service.snapshot().selectedConflictId];
    for (let i = 0; i < ids.length; i++) {
      seen.push(service.navigate('next').snapshot.selectedConflictId);
    }
    expect(seen.slice(0, ids.length)).toEqual(ids);
    expect(seen[ids.length]).toBe(ids[0]);
    expect(service.navigate('previous').snapshot.selectedConflictId).toBe(ids[ids.length - 1]);
    expect(service.snapshot().activeSheet).toBe(service.snapshot().tabs[2]?.key);
  });

  it('selects a sheet and a conflict, and rejects an unknown conflict id with a typed error', () => {
    const service = scenarioService('three-sheets');
    const ids = conflictIds(service.snapshot());
    expect(service.selectConflict(ids[5] ?? '').snapshot.activeSheet).toBe(service.snapshot().tabs[2]?.key);
    expect(service.selectSheet('no-such-sheet').snapshot.activeSheet).toBe(service.snapshot().tabs[2]?.key);
    try {
      service.selectConflict('nope');
      expect.unreachable();
    } catch (error: unknown) {
      expect(code(error)).toBe(ErrorCodes.unknownConflict);
    }
  });

  it('previews what an action would keep, discard and duplicate before it is applied', () => {
    const service = scenarioService('three-sheets');
    const ids = conflictIds(service.snapshot(), 'rows');
    const preview = service.preview([ids[1] ?? ''], 'combination-incoming-first');
    expect(preview.conflicts).toBe(1);
    expect(preview.duplicatedRows).toBeGreaterThan(0);
    expect(service.previewScope('workbook', 'incoming').conflicts).toBe(7);
  });
});

describe('drafts', () => {
  it('exports only the resolutions and restores them into a new session over the same versions', () => {
    const service = scenarioService('three-sheets');
    const ids = conflictIds(service.snapshot());
    service.resolve(ids[0] ?? '', 'incoming');
    service.resolve(ids[3] ?? '', 'combination-current-first');
    const draft = service.exportDraft();
    expect(JSON.stringify(draft)).not.toMatch(/CUST|Acme/);
    const other = scenarioService('three-sheets');
    expect(other.importDraft(draft)).toEqual({ restored: 2, stale: false });
    expect(other.snapshot().conflicts.map((c) => c.action)).toEqual(service.snapshot().conflicts.map((c) => c.action));
  });

  it('records an auto-merged conflict that was reverted, so a restore keeps it unresolved', () => {
    const service = scenarioService('three-sheets', { autoMergeOneSided: true });
    const auto = service.snapshot().conflicts.find((c) => c.status === 'auto-merged');
    service.revert(auto?.id ?? '');
    const draft = service.exportDraft();
    expect(draft.resolutions).toEqual([{ id: auto?.id, action: null }]);
    const other = scenarioService('three-sheets', { autoMergeOneSided: true });
    other.importDraft(draft);
    expect(other.snapshot().conflicts.find((c) => c.id === auto?.id)?.status).toBe('unresolved');
  });

  it('ignores a draft made for other workbook versions, unknown conflicts and unknown actions', () => {
    const service = scenarioService('three-sheets');
    service.resolve(conflictIds(service.snapshot())[0] ?? '', 'incoming');
    const draft = service.exportDraft();
    expect(scenarioService('multi-hunk').importDraft(draft)).toEqual({ restored: 0, stale: true });
    const target = scenarioService('three-sheets');
    const odd = { ...draft, resolutions: [{ id: 'unknown', action: 'incoming' as const }, { id: conflictIds(target.snapshot())[0] ?? '', action: 'bogus' as never }] };
    expect(target.importDraft(odd)).toEqual({ restored: 0, stale: false });
    expect(target.snapshot().unresolved).toBe(7);
  });
});

describe('Open in Excel copies', () => {
  it('offers the versions that exist and counts the unresolved conflicts a preview keeps as current', () => {
    expect(scenarioService('three-sheets').openOptions()).toEqual({ incoming: true, current: true, result: true, unresolved: 7 });
    const deleted = scenarioService('modify-delete').openOptions();
    expect(deleted.result).toBe(false);
  });

  it('returns the incoming and current versions unchanged', () => {
    const service = scenarioService('acceptance-append');
    const inputs = scenarioInputs('acceptance-append');
    expect(service.openCopy('incoming').bytes).toEqual(inputs.incoming);
    expect(service.openCopy('current').fileName).toBe('orders-append-current.xlsx');
  });

  it('writes a result preview that keeps the current rows for unresolved conflicts, then follows the resolutions', () => {
    const service = scenarioService('acceptance-append');
    const preview = service.openCopy('result');
    expect(preview.unresolved).toBe(1);
    expect(preview.fileName).toBe('orders-append-result-preview.xlsx');
    expect(rowCount(preview.bytes)).toBe(121);
    service.resolve(conflictIds(service.snapshot())[0] ?? '', 'combination-incoming-first');
    expect(rowCount(service.openCopy('result').bytes)).toBe(131);
  });

  it('says which version is missing instead of failing silently', () => {
    const service = scenarioService('modify-delete');
    expect(() => service.openCopy('result')).toThrow(/does not exist/);
    try {
      service.openCopy('result');
    } catch (error: unknown) {
      expect(error).toBeInstanceOf(ExcelMergeError);
      expect((error as ExcelMergeError).filesChanged).toBe(false);
    }
  });
});

describe('Accept Merge', () => {
  it('refuses while conflicts are unresolved and writes nothing', () => {
    const service = scenarioService('acceptance-append');
    try {
      service.prepareAccept();
      expect.unreachable();
    } catch (error: unknown) {
      expect(code(error)).toBe(ErrorCodes.mergeBlocked);
      expect((error as ExcelMergeError).message).toMatch(/1 unresolved/);
      expect((error as ExcelMergeError).filesChanged).toBe(false);
    }
  });

  it('keeps one side of a modify/delete conflict as it is, writing that version after a validated save', async () => {
    const service = scenarioService('modify-delete');
    service.applyScope('workbook', 'current');
    expect(service.prepareAccept()).toEqual({ file: { kind: 'keep', side: 'current' }, sheets: [], sheetsAdded: [], sheetsRemoved: [] });
    const target = path.join(dir, 'kept.xlsx');
    const result = await service.commitAccept({ target, backupDir: path.join(dir, 'backups') });
    expect(result.action).toBe('write');
    expect(await readFile(target)).toEqual(Buffer.from(scenarioInputs('modify-delete').current as Uint8Array));
  });

  it('resolves a modify/delete conflict as a deletion by backing the file up and leaving the deleting to the caller', async () => {
    const target = path.join(dir, 'gone.xlsx');
    const original = scenarioInputs('modify-delete').current as Uint8Array;
    await writeFile(target, original);
    const service = scenarioService('modify-delete', {}, { targetHash: sha256(original) });
    service.applyScope('workbook', 'incoming');
    expect(service.prepareAccept().file).toEqual({ kind: 'delete' });
    const result = await service.commitAccept({ target, backupDir: path.join(dir, 'backups') });
    expect(result.action).toBe('delete');
    expect(await readFile(result.backupPath ?? '')).toEqual(Buffer.from(original));
    expect(await readFile(target)).toEqual(Buffer.from(original));
  });

  it('deletes nothing it cannot back up: a file that changed since it was read, or one that is missing', async () => {
    const target = path.join(dir, 'gone.xlsx');
    await writeFile(target, 'edited by someone');
    const service = scenarioService('modify-delete');
    service.applyScope('workbook', 'incoming');
    service.prepareAccept();
    await expect(service.commitAccept({ target, backupDir: path.join(dir, 'backups') })).rejects.toMatchObject({ code: ErrorCodes.fileChanged });
    const missing = await service.commitAccept({ target: path.join(dir, 'never-existed.xlsx'), backupDir: path.join(dir, 'backups') });
    expect(missing).toEqual({ backupPath: undefined, action: 'delete' });
  });

  it('reports a backup that cannot be written or read as a typed error that changed nothing', async () => {
    const target = path.join(dir, 'gone.xlsx');
    const original = scenarioInputs('modify-delete').current as Uint8Array;
    await writeFile(target, original);
    const service = scenarioService('modify-delete', {}, { targetHash: sha256(original) });
    service.applyScope('workbook', 'incoming');
    service.prepareAccept();
    const blocked: SaveFs = { ...nodeFs, mkdir: () => Promise.reject(Object.assign(new Error('full'), { code: 'ENOSPC' })) };
    await expect(service.commitAccept({ target, backupDir: path.join(dir, 'backups'), fs: blocked })).rejects.toMatchObject({ code: ErrorCodes.saveFailed, filesChanged: false });
    const unreadable: SaveFs = { ...nodeFs, readFile: () => Promise.reject(Object.assign(new Error('denied'), { code: 'EACCES' })) };
    await expect(service.commitAccept({ target, backupDir: path.join(dir, 'backups'), fs: unreadable })).rejects.toMatchObject({ code: ErrorCodes.fileReadOnly, filesChanged: false });
  });

  it('summarises each sheet, then writes a validated workbook with the chosen rows (Scenario 1: 110 rows plus the header)', async () => {
    const service = scenarioService('acceptance-append');
    service.applyScope('workbook', 'incoming');
    const summary = service.prepareAccept();
    expect(summary.sheets).toEqual([{ name: 'Orders', rows: 111, conflicts: 1 }]);
    const target = path.join(dir, 'orders.xlsx');
    const result = await service.commitAccept({ target, backupDir: path.join(dir, 'backups') });
    expect(result.backupPath).toBeUndefined();
    expect(rowCount(await readFile(target))).toBe(111);
  });

  it('backs up an existing file first and replaces it', async () => {
    const target = path.join(dir, 'orders.xlsx');
    const original = scenarioInputs('acceptance-append').current as Uint8Array;
    await writeFile(target, original);
    const service = scenarioService('acceptance-append', {}, { targetHash: sha256(original) });
    service.applyScope('workbook', 'combination-current-first');
    service.prepareAccept();
    const result = await service.commitAccept({ target, backupDir: path.join(dir, 'backups') });
    expect(await readFile(result.backupPath ?? '')).toEqual(Buffer.from(original));
    expect(rowCount(await readFile(target))).toBe(131);
  });

  it('does not overwrite a file that changed on disk after the session read it', async () => {
    const target = path.join(dir, 'orders.xlsx');
    await writeFile(target, 'someone else wrote this');
    const service = scenarioService('acceptance-append');
    service.applyScope('workbook', 'incoming');
    service.prepareAccept();
    await expect(service.commitAccept({ target, backupDir: path.join(dir, 'backups') })).rejects.toMatchObject({ code: ErrorCodes.fileChanged });
    expect(await readFile(target, 'utf8')).toBe('someone else wrote this');
    expect((await readdir(dir)).filter((name) => name.endsWith('.tmp'))).toEqual([]);
  });

  it('cancels without leaving a partial file or touching the original', async () => {
    const target = path.join(dir, 'orders.xlsx');
    const original = scenarioInputs('acceptance-append').current as Uint8Array;
    await writeFile(target, original);
    const service = scenarioService('acceptance-append', {}, { targetHash: sha256(original) });
    service.applyScope('workbook', 'incoming');
    service.prepareAccept();
    const fs: SaveFs = {
      ...nodeFs,
      writeFile: async (file, data, options) => {
        await nodeFs.writeFile(file, data, options);
        service.cancel();
      },
    };
    await expect(service.commitAccept({ target, backupDir: path.join(dir, 'backups'), fs })).rejects.toMatchObject({ code: ErrorCodes.cancelled });
    expect(await readFile(target)).toEqual(Buffer.from(original));
    expect((await readdir(dir)).filter((name) => name.endsWith('.tmp'))).toEqual([]);
  });

  it('needs a fresh check after any change, so a stale write can never happen', async () => {
    const service = scenarioService('acceptance-append');
    service.applyScope('workbook', 'incoming');
    service.prepareAccept();
    service.revert(conflictIds(service.snapshot())[0] ?? '');
    await expect(service.commitAccept({ target: path.join(dir, 'x.xlsx'), backupDir: dir })).rejects.toMatchObject({ code: ErrorCodes.mergeBlocked });
  });

  it('a second Accept Merge in the same session expects the file the first one wrote', async () => {
    const target = path.join(dir, 'orders.xlsx');
    const service = scenarioService('acceptance-append');
    service.applyScope('workbook', 'incoming');
    service.prepareAccept();
    await service.commitAccept({ target, backupDir: path.join(dir, 'backups') });
    service.reset('workbook');
    service.applyScope('workbook', 'current');
    service.prepareAccept();
    const second = await service.commitAccept({ target, backupDir: path.join(dir, 'backups') });
    expect(second.backupPath).toBeDefined();
    expect(rowCount(await readFile(target))).toBe(121);
  });
});

describe('describeBlockers', () => {
  const t = makeTranslate({});
  it('names the sheet and cell, and counts the rest, without values', () => {
    const blockers = Array.from({ length: 7 }, (_, i) => ({ code: 'reference-removed' as const, sheet: 'Orders', cell: `A${i + 1}` }));
    const text = describeBlockers(blockers, t);
    expect(text).toContain('reference-removed (Orders A1)');
    expect(text).toContain('and 2 more');
    expect(describeBlockers([{ code: 'incoming-change', change: 'vba' }], t)).toBe('incoming-change (vba)');
    expect(describeBlockers([{ code: 'column-moved' }], t)).toBe('column-moved');
  });
});
