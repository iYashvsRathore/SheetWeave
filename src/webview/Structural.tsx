import type { ReactNode } from 'react';
import { ACTION_IDS, type ConflictView, type Snapshot } from '../shared/messages';
import { useT } from './i18n';
import { ACTION_LABELS, type Post } from './Panes';

/** Conflicts that are not row hunks (the file, a sheet, a column) get the four actions in a strip above the panes. */
export function Structural(props: { readonly snapshot: Snapshot; readonly post: Post }): ReactNode {
  const t = useT();
  const { snapshot, post } = props;
  const items: ConflictView[] = [];
  if (snapshot.fileConflict !== undefined) {
    items.push(snapshot.fileConflict);
  }
  for (const conflict of snapshot.conflicts) {
    if ((conflict.scope === 'sheet' || conflict.scope === 'column') && conflict.sheetKey === snapshot.activeSheet) {
      items.push(conflict);
    }
  }
  if (items.length === 0) {
    return null;
  }
  return (
    <section className="structural" aria-label={t('ui.structural')}>
      {items.map((conflict) => (
        <div key={conflict.id} className={`bar structural-bar${snapshot.selectedConflictId === conflict.id ? ' selected' : ''}`}>
          <span className="bar-label">{conflict.scope === 'file' ? t('ui.fileConflict') : t('ui.conflictOf', conflict.ordinal, conflict.total)}</span>
          <span className="description">{conflict.description}</span>
          <span className="grow" />
          {ACTION_IDS.map((action) => {
            const chosen = conflict.action === action;
            return (
              <button
                key={action}
                type="button"
                aria-pressed={chosen}
                className={chosen ? 'chosen' : undefined}
                onClick={() => {
                  post({ type: 'resolve', id: conflict.id, action });
                }}
              >
                {chosen ? '✓ ' : ''}
                {t(ACTION_LABELS[action])}
              </button>
            );
          })}
          {conflict.status === 'unresolved' ? null : (
            <button
              type="button"
              className="link"
              onClick={() => {
                post({ type: 'revert', id: conflict.id });
              }}
            >
              {t('ui.revert')}
            </button>
          )}
        </div>
      ))}
    </section>
  );
}
