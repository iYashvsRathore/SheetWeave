import { mkdir, readFile, rm, writeFile } from 'node:fs/promises';
import * as path from 'node:path';
import { ErrorCodes, ExcelMergeError } from '../shared/errors';
import { ACTION_IDS } from '../shared/messages';
import type { Translate } from '../shared/strings';
import { sha256 } from '../ooxml';
import type { Draft } from './mergeService';

/**
 * Drafts keep unsaved resolutions between sessions (Ctrl+S) and across hot exit. They live in
 * extension storage, outside the repository, and hold only conflict ids and chosen actions: never
 * cell values.
 */

export function draftFile(storageDir: string, sessionFile: string): string {
  return path.join(storageDir, 'drafts', `${sha256(new TextEncoder().encode(sessionFile)).slice(0, 32)}.json`);
}

export function serialiseDraft(draft: Draft): string {
  return JSON.stringify(draft);
}

/** Validates a draft read from disk. Returns `undefined` for anything that is not a draft. */
export function parseDraft(text: string): Draft | undefined {
  let raw: unknown;
  try {
    raw = JSON.parse(text);
  } catch {
    return undefined;
  }
  if (typeof raw !== 'object' || raw === null) {
    return undefined;
  }
  const record = raw as Record<string, unknown>;
  if (record.version !== 1 || typeof record.fingerprint !== 'string' || !Array.isArray(record.resolutions)) {
    return undefined;
  }
  const resolutions: Draft['resolutions'][number][] = [];
  for (const entry of record.resolutions as unknown[]) {
    if (typeof entry !== 'object' || entry === null) {
      return undefined;
    }
    const { id, action } = entry as Record<string, unknown>;
    if (typeof id !== 'string' || !(action === null || (typeof action === 'string' && (ACTION_IDS as readonly string[]).includes(action)))) {
      return undefined;
    }
    resolutions.push({ id, action: action as Draft['resolutions'][number]['action'] });
  }
  return { version: 1, fingerprint: record.fingerprint, resolutions };
}

export async function writeDraftFile(file: string, draft: Draft, name: string, t: Translate): Promise<void> {
  try {
    await mkdir(path.dirname(file), { recursive: true });
    await writeFile(file, serialiseDraft(draft), 'utf8');
  } catch (error: unknown) {
    throw new ExcelMergeError(ErrorCodes.draftFailed, t('host.error.draft', name), { filesChanged: false, nextStep: t('host.error.draft.next'), cause: error });
  }
}

/** Reads a draft; `undefined` when there is none. A damaged draft is reported and ignored, never trusted. */
export async function readDraftFile(file: string, name: string, t: Translate): Promise<Draft | undefined> {
  let text: string;
  try {
    text = await readFile(file, 'utf8');
  } catch (error: unknown) {
    if (error instanceof Error && 'code' in error && error.code === 'ENOENT') {
      return undefined;
    }
    throw new ExcelMergeError(ErrorCodes.draftFailed, t('host.error.draft', name), { filesChanged: false, nextStep: t('host.error.draft.next'), cause: error });
  }
  const draft = parseDraft(text);
  if (draft === undefined) {
    throw new ExcelMergeError(ErrorCodes.draftFailed, t('host.error.draft', name), { filesChanged: false, nextStep: t('host.error.draft.next') });
  }
  return draft;
}

export async function deleteDraftFile(file: string): Promise<void> {
  await rm(file, { force: true });
}
