import * as path from 'node:path';
import * as vscode from 'vscode';
import { folderSize, listBackups, purgeFolder, restoreBackup, type BackupEntry } from './backups';
import { translate } from './mergeEditor';
import type { StringKey } from '../shared/strings';

/**
 * Commands that act on what the extension keeps in its storage: restore a backup over a workbook,
 * and purge backups or drafts. Every one asks first and says what it did.
 */

function size(bytes: number): string {
  return bytes < 1024 * 1024 ? `${Math.max(1, Math.round(bytes / 1024))} KB` : `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
}

export async function restoreBackupCommand(storage: string): Promise<void> {
  const t = translate;
  const entries = await listBackups(path.join(storage, 'backups'), t);
  if (entries.length === 0) {
    void vscode.window.showInformationMessage(t('host.backup.none'));
    return;
  }
  const picked = await vscode.window.showQuickPick(
    entries.map((entry: BackupEntry) => ({ label: path.basename(entry.target), description: entry.created.toLocaleString(), detail: entry.target, entry })),
    { title: t('host.backup.pick'), matchOnDetail: true },
  );
  if (picked === undefined) {
    return;
  }
  const { entry } = picked;
  const button = t('host.backup.restoreButton');
  const choice = await vscode.window.showWarningMessage(t('host.backup.confirm', path.basename(entry.target)), { modal: true, detail: t('host.backup.confirmDetail', entry.target, entry.created.toLocaleString(), size(entry.size)) }, button);
  if (choice !== button) {
    return;
  }
  await restoreBackup(entry, t);
  void vscode.window.showInformationMessage(t('host.backup.restored', entry.target));
}

interface PurgeLabels {
  readonly none: StringKey;
  readonly confirm: StringKey;
  readonly detail: StringKey;
  readonly done: StringKey;
}

async function purge(folder: string, labels: PurgeLabels): Promise<void> {
  const t = translate;
  const before = await folderSize(folder, t);
  if (before.files === 0) {
    void vscode.window.showInformationMessage(t(labels.none));
    return;
  }
  const button = t('host.purge.button');
  const choice = await vscode.window.showWarningMessage(t(labels.confirm), { modal: true, detail: `${t(labels.detail)}\n${t('host.purge.count', before.files, size(before.bytes))}` }, button);
  if (choice !== button) {
    return;
  }
  const removed = await purgeFolder(folder, t);
  void vscode.window.showInformationMessage(t(labels.done, removed.files));
}

export function purgeBackupsCommand(storage: string): Promise<void> {
  return purge(path.join(storage, 'backups'), { none: 'host.backup.none', confirm: 'host.purge.backups.confirm', detail: 'host.purge.backups.detail', done: 'host.purge.backups.done' });
}

export function deleteDraftsCommand(storage: string): Promise<void> {
  return purge(path.join(storage, 'drafts'), { none: 'host.drafts.none', confirm: 'host.purge.drafts.confirm', detail: 'host.purge.drafts.detail', done: 'host.purge.drafts.done' });
}
