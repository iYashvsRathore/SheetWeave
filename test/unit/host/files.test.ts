import { mkdir, mkdtemp, readFile, rm, stat, writeFile, utimes } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import * as path from 'node:path';
import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import { deleteDraftFile, draftFile, parseDraft, readDraftFile, serialiseDraft, writeDraftFile } from '../../../src/host/drafts';
import { createFixtureSession, listFixtureScenarios } from '../../../src/host/fixtureSession';
import type { Draft } from '../../../src/host/mergeService';
import { parseDescriptor, readInputs, SESSION_FILE_SUFFIX, type FileReader } from '../../../src/host/sessionFile';
import { TemporaryCopies } from '../../../src/host/temporaryCopies';
import { ErrorCodes } from '../../../src/shared/errors';
import { makeTranslate } from '../../../src/shared/strings';

const t = makeTranslate({});
let dir: string;
beforeEach(async () => {
  dir = await mkdtemp(path.join(tmpdir(), 'emr-files-'));
});
afterEach(async () => {
  await rm(dir, { recursive: true, force: true });
});

const sessionJson = (extra: Record<string, unknown> = {}): string =>
  JSON.stringify({ version: 1, name: 'sales.xlsx', incomingRef: 'feature/q4', currentRef: 'main', current: 'c.xlsx', incoming: 'i.xlsx', base: 'b.xlsx', output: 'out.xlsx', ...extra });

describe('session file', () => {
  const file = path.join(dir || 'x', `a${SESSION_FILE_SUFFIX}`);

  it('resolves relative paths against the session file folder', () => {
    const base = path.join(path.sep, 'repo', 'session.sheetweave.json');
    const descriptor = parseDescriptor(sessionJson(), base, t);
    expect(descriptor.current).toBe(path.resolve(path.dirname(base), 'c.xlsx'));
    expect(descriptor.output).toBe(path.resolve(path.dirname(base), 'out.xlsx'));
    expect(descriptor.incomingRef).toBe('feature/q4');
  });

  it('allows a missing base (add/add) or one missing side (modify/delete), but not both sides missing', () => {
    expect(parseDescriptor(sessionJson({ base: undefined }), file, t).base).toBeUndefined();
    expect(parseDescriptor(sessionJson({ incoming: undefined }), file, t).incoming).toBeUndefined();
    expect(() => parseDescriptor(sessionJson({ current: undefined, incoming: undefined }), file, t)).toThrow(/neither a current nor an incoming/);
  });

  it('strips folders from the displayed name', () => {
    expect(parseDescriptor(sessionJson({ name: '../../secret/sales.xlsx' }), file, t).name).toBe('sales.xlsx');
  });

  it.each([
    ['not JSON', '{nope', /not valid JSON/],
    ['not an object', '42', /not an object/],
    ['wrong version', sessionJson({ version: 2 }), /version is not 1/],
    ['no output', sessionJson({ output: undefined }), /"output" must be a non-empty string/],
    ['empty ref', sessionJson({ currentRef: '' }), /"currentRef" must be a non-empty string/],
    ['numeric path', sessionJson({ current: 5 }), /"current" must be a non-empty string/],
  ])('rejects a session file that is %s, naming the file and leaving everything unchanged', (_name, text, reason) => {
    try {
      parseDescriptor(text, file, t);
      expect.unreachable();
    } catch (error: unknown) {
      expect(error).toMatchObject({ code: ErrorCodes.invalidSession, filesChanged: false });
      expect((error as Error).message).toMatch(reason);
      expect((error as Error).message).toContain(path.basename(file));
    }
  });

  it('reads the three versions and the hash of an existing output', async () => {
    const files = new Map<string, Uint8Array>([
      ['/w/b', new Uint8Array([1])],
      ['/w/c', new Uint8Array([2])],
      ['/w/i', new Uint8Array([3])],
      ['/w/o', new Uint8Array([4])],
    ]);
    const reader: FileReader = {
      read: (f) => {
        const bytes = files.get(f);
        return bytes === undefined ? Promise.reject(Object.assign(new Error('missing'), { code: 'ENOENT' })) : Promise.resolve(bytes);
      },
    };
    const descriptor = { name: 'o', incomingRef: 'I', currentRef: 'C', base: '/w/b', current: '/w/c', incoming: '/w/i', output: '/w/o' };
    const inputs = await readInputs(descriptor, t, reader);
    expect([...(inputs.base ?? [])]).toEqual([1]);
    expect(inputs.targetHash).toMatch(/^[0-9a-f]{64}$/);
    files.delete('/w/o');
    expect((await readInputs(descriptor, t, reader)).targetHash).toBeUndefined();
  });

  it('reports a missing or unreadable input by file name, as retryable and unchanged', async () => {
    const reader: FileReader = { read: () => Promise.reject(Object.assign(new Error('denied'), { code: 'EACCES' })) };
    await expect(readInputs({ name: 'o', incomingRef: 'I', currentRef: 'C', base: undefined, current: '/w/c.xlsx', incoming: undefined, output: '/w/o.xlsx' }, t, reader)).rejects.toMatchObject({
      code: ErrorCodes.inputUnreadable,
      filesChanged: false,
      retryable: true,
    });
    const onlyOutput: FileReader = { read: (f) => (f.endsWith('c.xlsx') ? Promise.resolve(new Uint8Array([1])) : Promise.reject(Object.assign(new Error('denied'), { code: 'EACCES' }))) };
    await expect(readInputs({ name: 'o', incomingRef: 'I', currentRef: 'C', base: undefined, current: '/w/c.xlsx', incoming: undefined, output: '/w/o.xlsx' }, t, onlyOutput)).rejects.toMatchObject({ code: ErrorCodes.inputUnreadable });
  });
});

describe('drafts', () => {
  const draft: Draft = { version: 1, fingerprint: 'abc', resolutions: [{ id: 'x', action: 'incoming' }, { id: 'y', action: null }] };

  it('round-trips through a file in extension storage and uses a stable name per session file', async () => {
    const file = draftFile(dir, '/a/b.sheetweave.json');
    expect(file).toBe(draftFile(dir, '/a/b.sheetweave.json'));
    expect(file).not.toBe(draftFile(dir, '/a/c.sheetweave.json'));
    await writeDraftFile(file, draft, 'b', t);
    expect(await readDraftFile(file, 'b', t)).toEqual(draft);
    await deleteDraftFile(file);
    expect(await readDraftFile(file, 'b', t)).toBeUndefined();
    await deleteDraftFile(file);
  });

  it.each([
    ['not JSON', '{'],
    ['not an object', '3'],
    ['wrong version', '{"version":2,"fingerprint":"a","resolutions":[]}'],
    ['no resolutions', '{"version":1,"fingerprint":"a"}'],
    ['entry not an object', '{"version":1,"fingerprint":"a","resolutions":[1]}'],
    ['unknown action', '{"version":1,"fingerprint":"a","resolutions":[{"id":"x","action":"bogus"}]}'],
  ])('does not trust a draft that is %s', async (_name, text) => {
    expect(parseDraft(text)).toBeUndefined();
    const file = path.join(dir, 'bad.json');
    await writeFile(file, text);
    await expect(readDraftFile(file, 'b', t)).rejects.toMatchObject({ code: ErrorCodes.draftFailed, filesChanged: false });
  });

  it('accepts what it wrote', () => {
    expect(parseDraft(serialiseDraft(draft))).toEqual(draft);
  });

  it('reports a draft it cannot write or read as a typed error', async () => {
    const blocker = path.join(dir, 'file');
    await writeFile(blocker, 'x');
    await expect(writeDraftFile(path.join(blocker, 'sub', 'd.json'), draft, 'b', t)).rejects.toMatchObject({ code: ErrorCodes.draftFailed });
    await expect(readDraftFile(dir, 'b', t)).rejects.toMatchObject({ code: ErrorCodes.draftFailed });
  });
});

describe('temporary copies', () => {
  it('writes read-only copies outside the repository and deletes them when the session ends', async () => {
    const copies = new TemporaryCopies(path.join(dir, 'open-in-excel'), t);
    const file = await copies.write('sales-incoming.xlsx', new Uint8Array([1, 2, 3]));
    expect(file.startsWith(path.join(dir, 'open-in-excel'))).toBe(true);
    expect([...(await readFile(file))]).toEqual([1, 2, 3]);
    await expect(writeFile(file, 'x')).rejects.toBeDefined();
    const again = await copies.write('sales-incoming.xlsx', new Uint8Array([9]));
    expect(again).toBe(file);
    expect([...(await readFile(file))]).toEqual([9]);
    await copies.dispose();
    await expect(stat(file)).rejects.toMatchObject({ code: 'ENOENT' });
    await copies.dispose();
  });

  it('keeps only the file name, so a crafted name cannot leave the session folder', async () => {
    const copies = new TemporaryCopies(path.join(dir, 'o'), t);
    const file = await copies.write('..\\..\\evil.xlsx', new Uint8Array([1]));
    expect(path.dirname(file).startsWith(path.join(dir, 'o'))).toBe(true);
    await copies.dispose();
  });

  it('reports a copy it cannot write as a typed, retryable error that changed nothing', async () => {
    const blocker = path.join(dir, 'blocker');
    await writeFile(blocker, 'x');
    const copies = new TemporaryCopies(path.join(blocker, 'sub'), t);
    await expect(copies.write('a.xlsx', new Uint8Array([1]))).rejects.toMatchObject({ code: ErrorCodes.openCopyFailed, filesChanged: false, retryable: true });
  });

  it('removes copies left by a crashed session once they are old, and keeps recent ones that may belong to another window', async () => {
    const root = path.join(dir, 'open-in-excel');
    await mkdir(path.join(root, 'session-old'), { recursive: true });
    await mkdir(path.join(root, 'session-new'), { recursive: true });
    const old = new Date(Date.now() - 3 * 24 * 3600 * 1000);
    await utimes(path.join(root, 'session-old'), old, old);
    expect(await TemporaryCopies.purgeStale(root, 24 * 3600 * 1000)).toBe(1);
    await expect(stat(path.join(root, 'session-old'))).rejects.toBeDefined();
    await expect(stat(path.join(root, 'session-new'))).resolves.toBeDefined();
    expect(await TemporaryCopies.purgeStale(path.join(dir, 'missing'), 1)).toBe(0);
  });

  it('rethrows an unexpected error while purging', async () => {
    const file = path.join(dir, 'not-a-folder');
    await writeFile(file, 'x');
    await expect(TemporaryCopies.purgeStale(file, 1)).rejects.toBeDefined();
  });
});

describe('fixture sessions (development entry)', () => {
  it('lists the generated scenarios that have a current or incoming workbook', async () => {
    const root = path.resolve('test', 'fixtures', 'generated');
    const scenarios = await listFixtureScenarios(root, t);
    expect(scenarios.map((s) => s.id)).toContain('three-sheets');
    expect(scenarios.length).toBeGreaterThanOrEqual(13);
  });

  it('explains how to generate the fixtures when they are missing', async () => {
    await expect(listFixtureScenarios(path.join(dir, 'none'), t)).rejects.toMatchObject({ code: ErrorCodes.inputUnreadable, filesChanged: false });
  });

  it('writes a session file that points at the fixtures and writes its output next to itself, never over a fixture', async () => {
    const root = path.resolve('test', 'fixtures', 'generated');
    const scenario = (await listFixtureScenarios(root, t)).find((s) => s.id === 'three-sheets');
    const file = await createFixtureSession(scenario as NonNullable<typeof scenario>, root, path.join(dir, 'sessions'));
    expect(file.endsWith(`three-sheets${SESSION_FILE_SUFFIX}`)).toBe(true);
    const descriptor = parseDescriptor(await readFile(file, 'utf8'), file, t);
    expect(descriptor.output.startsWith(path.join(dir, 'sessions'))).toBe(true);
    expect(descriptor.base?.startsWith(root)).toBe(true);
    const inputs = await readInputs(descriptor, t);
    expect(inputs.current?.length).toBeGreaterThan(1000);
    expect(inputs.targetHash).toBeUndefined();
  });
});
