import { mkdtemp, readFile, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import * as path from 'node:path';
import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import { MergeController } from '../../../src/host/controller';
import { createLocalClient, workerFailure } from '../../../src/host/rpc';
import { ErrorCodes } from '../../../src/shared/errors';
import type { Snapshot } from '../../../src/shared/messages';
import { Fake } from './fakeDeps';
let dir: string;
beforeEach(async () => {
  dir = await mkdtemp(path.join(tmpdir(), 'emr-controller-'));
});
afterEach(async () => {
  await rm(dir, { recursive: true, force: true });
});

async function open(id: string, tweak: (fake: Fake) => void = () => undefined): Promise<{ fake: Fake; controller: MergeController }> {
  const fake = new Fake(id);
  fake.target = path.join(dir, 'out.xlsx');
  tweak(fake);
  const controller = new MergeController(fake.deps());
  await controller.start(fake.inputs);
  await controller.handle({ type: 'ready' });
  return { fake, controller };
}

const rowsConflict = (snapshot: Snapshot, n = 0): string => snapshot.conflicts.filter((c) => c.scope === 'rows')[n]?.id ?? '';

describe('start and ready', () => {
  it('sends the translated strings, the theme setting and the snapshot when the window is ready', async () => {
    const { fake } = await open('three-sheets', (f) => (f.settings = { ...f.settings, theme: 'dark' }));
    expect(fake.posts[0]).toMatchObject({ type: 'init', theme: 'dark' });
    expect(fake.last.unresolved).toBe(7);
  });
});

describe('resolving one conflict', () => {
  it('asks first, naming the action on the button, and shows feedback with Undo after', async () => {
    const { fake, controller } = await open('three-sheets');
    await controller.handle({ type: 'resolve', id: rowsConflict(fake.last), action: 'incoming' });
    expect(fake.confirms).toHaveLength(1);
    expect(fake.confirms[0]?.message).toBe('Accept Incoming?');
    expect(fake.confirms[0]?.buttons).toEqual(['Accept Incoming', "Accept Incoming and don't ask again this session"]);
    expect(fake.confirms[0]?.detail).toMatch(/File: orders|File: sales|File: /);
    expect(fake.last.unresolved).toBe(6);
    expect(fake.changed).toBe(1);
    const notice = fake.posts.find((m) => m.type === 'notice');
    expect(notice).toMatchObject({ notice: { text: 'Conflict 1 of 1: Accept Incoming.', undo: true } });
    expect(fake.statuses).toContain('Conflict 1 of 1: Accept Incoming.');
  });

  it('changes nothing when the confirmation is cancelled', async () => {
    const { fake, controller } = await open('three-sheets', (f) => (f.answer = () => undefined));
    const before = fake.last;
    await controller.handle({ type: 'resolve', id: rowsConflict(before), action: 'current' });
    expect(fake.last).toBe(before);
    expect(fake.changed).toBe(0);
    expect(fake.notices()).toEqual([]);
  });

  it('stops asking for plain hunks after "don\'t ask again this session"', async () => {
    const { fake, controller } = await open('three-sheets', (f) => (f.answer = (c) => c.buttons[1]));
    await controller.handle({ type: 'resolve', id: rowsConflict(fake.last, 0), action: 'incoming' });
    await controller.handle({ type: 'resolve', id: rowsConflict(fake.last, 1), action: 'current' });
    expect(fake.confirms).toHaveLength(1);
    expect(fake.last.unresolved).toBe(5);
  });

  it('does not ask for a plain hunk when sheetWeave.confirmHunkActions is off', async () => {
    const { fake, controller } = await open('three-sheets', (f) => (f.settings = { ...f.settings, confirmHunkActions: false }));
    await controller.handle({ type: 'resolve', id: rowsConflict(fake.last), action: 'incoming' });
    expect(fake.confirms).toHaveLength(0);
    expect(fake.last.unresolved).toBe(6);
  });

  it('always warns before Accept Combination duplicates modified rows, even when prompts are off, and offers no "don\'t ask again"', async () => {
    const { fake, controller } = await open('three-sheets', (f) => (f.settings = { ...f.settings, confirmHunkActions: false }));
    const id = fake.last.conflicts.filter((c) => c.scope === 'rows')[1]?.id ?? '';
    await controller.handle({ type: 'resolve', id, action: 'combination-current-first' });
    expect(fake.confirms).toHaveLength(1);
    expect(fake.confirms[0]?.buttons).toEqual(['Accept Combination (Current First)']);
    expect(fake.confirms[0]?.detail).toMatch(/Warning: \d+ modified row\(s\) will appear twice/);
  });

  it('cancelling the duplicate warning leaves the conflict unresolved', async () => {
    const { fake, controller } = await open('three-sheets', (f) => {
      f.settings = { ...f.settings, confirmHunkActions: false };
      f.answer = () => undefined;
    });
    const id = fake.last.conflicts.filter((c) => c.scope === 'rows')[1]?.id ?? '';
    await controller.handle({ type: 'resolve', id, action: 'combination-incoming-first' });
    expect(fake.last.unresolved).toBe(7);
  });

  it('warns about duplicate keys, naming how many and which', async () => {
    const { fake, controller } = await open('three-sheets', (f) => {
      f.settings = { ...f.settings, confirmHunkActions: false };
      f.makeClient = () => {
        const real = createLocalClient();
        return { ...real, preview: async (ids, action) => ({ ...(await real.preview(ids, action)), duplicateKeys: ['CUST-005', 'CUST-006'] }) };
      };
    });
    await controller.handle({ type: 'resolve', id: rowsConflict(fake.last), action: 'incoming' });
    expect(fake.confirms[0]?.detail).toContain('Warning: 2 key value(s) will occur more than once (CUST-005, CUST-006).');
  });

  it('ignores a conflict id it does not know', async () => {
    const { fake, controller } = await open('three-sheets');
    await controller.handle({ type: 'resolve', id: 'nope', action: 'incoming' });
    expect(fake.confirms).toHaveLength(0);
  });
});

describe('Apply to sheet and Apply to workbook', () => {
  it('always asks, with counts, then reports rows kept and discarded and allows Undo', async () => {
    const { fake, controller } = await open('three-sheets', (f) => (f.settings = { ...f.settings, confirmHunkActions: false }));
    await controller.handle({ type: 'applyScope', scope: 'workbook', action: 'current' });
    expect(fake.confirms).toHaveLength(1);
    expect(fake.confirms[0]?.message).toBe('Accept Current for 7 conflict(s)?');
    expect(fake.confirms[0]?.detail).toMatch(/This changes 7 unresolved conflict\(s\)\. Conflicts that are already resolved or auto-merged are left alone\./);
    expect(fake.confirms[0]?.detail).toMatch(/Rows kept: \d+\. Rows discarded: \d+\./);
    expect(fake.last.unresolved).toBe(0);
    expect(fake.notices().at(-1)).toMatch(/^Accept Current applied to 7 conflict\(s\)\. Rows kept: \d+, rows discarded: \d+\.$/);
  });

  it('changes nothing when cancelled', async () => {
    const { fake, controller } = await open('three-sheets', (f) => (f.answer = () => undefined));
    await controller.handle({ type: 'applyScope', scope: 'sheet', action: 'incoming' });
    expect(fake.last.unresolved).toBe(7);
    expect(fake.changed).toBe(0);
  });

  it('says so, without a prompt, when nothing is unresolved in the scope', async () => {
    const { fake, controller } = await open('three-sheets', (f) => (f.settings = { ...f.settings, confirmHunkActions: false }));
    await controller.handle({ type: 'applyScope', scope: 'workbook', action: 'incoming' });
    fake.confirms.length = 0;
    await controller.handle({ type: 'applyScope', scope: 'workbook', action: 'incoming' });
    expect(fake.confirms).toHaveLength(0);
    expect(fake.notices().at(-1)).toBe('There are no unresolved conflicts in the whole workbook.');
  });

  it('names the active sheet for Apply to sheet', async () => {
    const { fake, controller } = await open('three-sheets');
    await controller.handle({ type: 'applyScope', scope: 'sheet', action: 'incoming' });
    expect(fake.confirms[0]?.detail).toContain('Scope: Orders');
  });
});

describe('Revert, Reset, Undo and Redo', () => {
  it('reverts without a prompt and can be undone', async () => {
    const { fake, controller } = await open('three-sheets', (f) => (f.settings = { ...f.settings, confirmHunkActions: false }));
    const id = rowsConflict(fake.last);
    await controller.handle({ type: 'resolve', id, action: 'incoming' });
    fake.confirms.length = 0;
    await controller.handle({ type: 'revert', id });
    expect(fake.confirms).toHaveLength(0);
    expect(fake.last.unresolved).toBe(7);
    await controller.handle({ type: 'undo' });
    expect(fake.last.unresolved).toBe(6);
    await controller.handle({ type: 'redo' });
    expect(fake.last.unresolved).toBe(7);
    expect(fake.notices().slice(-2)).toEqual(['Undone.', 'Redone.']);
  });

  it('does nothing for undo and redo when there is nothing to undo or redo', async () => {
    const { fake, controller } = await open('three-sheets');
    const before = fake.posts.length;
    await controller.handle({ type: 'undo' });
    await controller.handle({ type: 'redo' });
    expect(fake.posts).toHaveLength(before);
  });

  it('asks before resetting, naming how many resolutions go, and honours Cancel', async () => {
    const { fake, controller } = await open('three-sheets', (f) => (f.settings = { ...f.settings, confirmHunkActions: false }));
    await controller.handle({ type: 'applyScope', scope: 'workbook', action: 'incoming' });
    fake.confirms.length = 0;
    fake.answer = () => undefined;
    await controller.handle({ type: 'reset', scope: 'workbook' });
    expect(fake.confirms[0]?.message).toBe('Reset resolutions for the whole workbook?');
    expect(fake.confirms[0]?.detail).toContain('returns 7 resolved or auto-merged conflict(s) to unresolved');
    expect(fake.last.unresolved).toBe(0);
    fake.answer = (c) => c.buttons[0];
    await controller.handle({ type: 'reset', scope: 'workbook' });
    expect(fake.last.unresolved).toBe(7);
    expect(fake.notices().at(-1)).toBe('7 conflict(s) in the whole workbook are unresolved again.');
  });

  it('says so, without a prompt, when there is nothing to reset', async () => {
    const { fake, controller } = await open('three-sheets');
    await controller.handle({ type: 'reset', scope: 'sheet' });
    expect(fake.confirms).toHaveLength(0);
    expect(fake.notices().at(-1)).toBe('There are no resolutions to reset in Orders.');
  });
});

describe('navigation and view', () => {
  it('moves between conflicts, sheets and folds without any prompt', async () => {
    const { fake, controller } = await open('three-sheets');
    const first = fake.last.selectedConflictId;
    await controller.handle({ type: 'navigate', direction: 'next' });
    expect(fake.last.selectedConflictId).not.toBe(first);
    await controller.handle({ type: 'selectSheet', key: fake.last.tabs[2]?.key ?? '' });
    expect(fake.last.activeSheet).toBe(fake.last.tabs[2]?.key);
    await controller.handle({ type: 'selectConflict', id: first ?? '' });
    expect(fake.last.selectedConflictId).toBe(first);
    await controller.handle({ type: 'setShowOnlyChanged', value: false });
    expect(fake.last.showOnlyChanged).toBe(false);
    await controller.handle({ type: 'toggleFold', id: 'p0' });
    expect(fake.confirms).toHaveLength(0);
    expect(fake.changed).toBe(0);
  });

  it('writes the theme setting and tells the window, without a prompt', async () => {
    const { fake, controller } = await open('three-sheets');
    await controller.handle({ type: 'setTheme', theme: 'light' });
    expect(fake.themes).toEqual(['light']);
    expect(fake.posts.at(-1)).toEqual({ type: 'theme', theme: 'light' });
    expect(fake.confirms).toHaveLength(0);
  });
});

describe('Refresh', () => {
  it('does not ask when nothing is resolved, and reads the versions again', async () => {
    const { fake, controller } = await open('three-sheets');
    await controller.handle({ type: 'refresh' });
    expect(fake.confirms).toHaveLength(0);
    expect(fake.reads).toBe(1);
    expect(fake.notices().at(-1)).toBe('Refreshed. The workbook has 7 conflict(s).');
    expect(fake.posts.filter((m) => m.type === 'busy')).toEqual([{ type: 'busy', busy: true }, { type: 'busy', busy: false }]);
  });

  it('asks first when resolutions would be discarded, and Cancel keeps them and reads nothing', async () => {
    const { fake, controller } = await open('three-sheets', (f) => (f.settings = { ...f.settings, confirmHunkActions: false }));
    await controller.handle({ type: 'applyScope', scope: 'workbook', action: 'incoming' });
    fake.confirms.length = 0;
    fake.answer = () => undefined;
    await controller.handle({ type: 'refresh' });
    expect(fake.confirms[0]?.detail).toContain('discards 7 resolution(s)');
    expect(fake.reads).toBe(0);
    expect(fake.last.unresolved).toBe(0);
    fake.answer = (c) => c.buttons[0];
    await controller.handle({ type: 'refresh' });
    expect(fake.reads).toBe(1);
    expect(fake.last.unresolved).toBe(7);
  });

  it('leaves the session as it was when the files cannot be read, and stops showing busy', async () => {
    const { fake, controller } = await open('three-sheets', (f) => {
      f.readFails = true;
    });
    const before = fake.last;
    await expect(controller.handle({ type: 'refresh' })).rejects.toMatchObject({ code: ErrorCodes.inputUnreadable });
    expect(fake.posts.at(-1)).toEqual({ type: 'busy', busy: false });
    expect(fake.last).toBe(before);
    expect(fake.last.total).toBe(7);
  });
});
describe('Accept Merge', () => {
  it('is refused with a typed error while conflicts are unresolved, and nothing is written', async () => {
    const { fake, controller } = await open('acceptance-append');
    await expect(controller.handle({ type: 'acceptMerge' })).rejects.toMatchObject({ code: ErrorCodes.mergeBlocked });
    expect(fake.confirms).toHaveLength(0);
    await expect(readFile(fake.target)).rejects.toMatchObject({ code: 'ENOENT' });
    expect(fake.posts.at(-1)).toEqual({ type: 'busy', busy: false });
  });

  it('asks with a per-sheet summary, then writes, reports the result, and runs the after-accept step', async () => {
    const { fake, controller } = await open('acceptance-append', (f) => (f.settings = { ...f.settings, confirmHunkActions: false }));
    await controller.handle({ type: 'applyScope', scope: 'workbook', action: 'incoming' });
    fake.confirms.length = 0;
    await controller.handle({ type: 'acceptMerge' });
    expect(fake.confirms[0]?.message).toBe('Accept the merge of orders-append.xlsx?');
    expect(fake.confirms[0]?.buttons).toEqual(['Accept Merge']);
    expect(fake.confirms[0]?.detail).toContain('Sheet Orders: 111 rows, 1 conflict(s) resolved.');
    expect(fake.confirms[0]?.detail).toContain('backed up first');
    expect(fake.progressTitles).toEqual(['Saving the merged orders-append.xlsx']);
    expect(fake.accepted).toEqual([fake.target]);
    expect((await readFile(fake.target)).length).toBeGreaterThan(1000);
    expect(fake.infos.at(-1)).toContain('Merged orders-append.xlsx and saved it to');
    expect(fake.infos.at(-1)).toContain('There was no previous file to back up.');
  });

  it('writes nothing and skips the after-accept step when the user cancels', async () => {
    const { fake, controller } = await open('acceptance-append', (f) => (f.settings = { ...f.settings, confirmHunkActions: false }));
    await controller.handle({ type: 'applyScope', scope: 'workbook', action: 'incoming' });
    fake.answer = () => undefined;
    await controller.handle({ type: 'acceptMerge' });
    await expect(readFile(fake.target)).rejects.toMatchObject({ code: 'ENOENT' });
    expect(fake.accepted).toEqual([]);
    expect(fake.infos).toEqual([]);
    expect(fake.posts.at(-1)).toEqual({ type: 'busy', busy: false });
  });

  it('ignores other messages while it is running, so two writes can never overlap', async () => {
    const { fake, controller } = await open('acceptance-append', (f) => (f.settings = { ...f.settings, confirmHunkActions: false }));
    await controller.handle({ type: 'applyScope', scope: 'workbook', action: 'incoming' });
    let release: (value: string | undefined) => void = () => undefined;
    fake.gate = new Promise((resolve) => (release = resolve));
    const running = controller.handle({ type: 'acceptMerge' });
    await new Promise((resolve) => setTimeout(resolve, 20));
    const changedBefore = fake.changed;
    await controller.handle({ type: 'revert', id: fake.last.conflicts[0]?.id ?? '' });
    expect(fake.changed).toBe(changedBefore);
    release(undefined);
    await running;
    expect(fake.last.unresolved).toBe(0);
  });
});
describe('Open in Excel', () => {
  it('offers incoming, current and the result preview, stating how many unresolved conflicts the preview keeps as current', async () => {
    const { fake, controller } = await open('three-sheets', (f) => (f.pickAnswer = () => undefined));
    await controller.handle({ type: 'openInExcel' });
    expect(fake.picks[0]?.map((c) => c.label)).toEqual(['Incoming', 'Current', 'Result preview']);
    expect(fake.picks[0]?.[2]?.detail).toBe('The merge result so far. 7 unresolved conflict(s) keep the current rows.');
    expect(fake.copies).toEqual([]);
  });

  it('writes and opens the chosen copy, and tells the user where it is', async () => {
    const { fake, controller } = await open('three-sheets', (f) => (f.pickAnswer = () => 'result'));
    await controller.handle({ type: 'openInExcel' });
    expect(fake.copies).toHaveLength(1);
    expect(fake.copies[0]?.fileName).toBe('sales-report-result-preview.xlsx');
    expect(fake.notices().at(-1)).toContain('Opened a read-only copy at');
    expect(fake.infos).toHaveLength(1);
    expect(fake.posts.at(-1)).toEqual({ type: 'busy', busy: false });
  });

  it('only offers versions that exist', async () => {
    const { fake, controller } = await open('modify-delete', (f) => (f.pickAnswer = () => undefined));
    await controller.handle({ type: 'openInExcel' });
    expect(fake.picks[0]?.map((c) => c.version).sort()).toEqual(['current']);
  });
});

describe('worker failure', () => {
  it('starts a new worker on the next load after one failed, and keeps reporting the typed error', async () => {
    let failing = false;
    const { fake, controller } = await open('three-sheets', (f) => {
      f.makeClient = () => {
        const real = createLocalClient();
        return {
          ...real,
          snapshot: () => (failing ? Promise.reject(workerFailure('the worker stopped', 'reopen')) : real.snapshot()),
          preview: () => (failing ? Promise.reject(workerFailure('the worker stopped', 'reopen')) : real.preview([], 'incoming')),
        };
      };
    });
    expect(fake.clients).toBe(1);
    failing = true;
    await expect(controller.handle({ type: 'resolve', id: rowsConflict(fake.last), action: 'incoming' })).rejects.toMatchObject({ code: ErrorCodes.workerFailed });
    failing = false;
    await controller.handle({ type: 'refresh' });
    expect(fake.clients).toBe(2);
    expect(fake.last.total).toBe(7);
  });
});