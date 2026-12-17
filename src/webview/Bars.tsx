import type { ReactNode } from 'react';
import { ACTION_IDS, type ApplyCounts, type MenuScope, type Snapshot, type ThemeSetting } from '../shared/messages';
import { useT } from './i18n';
import { Menu, type MenuItem } from './Menu';
import { ACTION_LABELS, type Post } from './Panes';

export function TitleBar(props: { readonly snapshot: Snapshot; readonly theme: ThemeSetting; readonly busy: boolean; readonly post: Post }): ReactNode {
  const t = useT();
  const { snapshot, theme, busy, post } = props;
  const done = snapshot.unresolved === 0;
  const themes: { readonly value: ThemeSetting; readonly label: string }[] = [
    { value: 'auto', label: t('ui.theme.auto') },
    { value: 'light', label: t('ui.theme.light') },
    { value: 'dark', label: t('ui.theme.dark') },
  ];
  const items: MenuItem[] = [
    {
      label: t('ui.openInExcel'),
      onSelect: () => {
        post({ type: 'openInExcel' });
      },
    },
    {
      label: t('ui.refresh'),
      onSelect: () => {
        post({ type: 'refresh' });
      },
    },
    ...themes.map(
      (option, index): MenuItem => ({
        label: option.label,
        checked: theme === option.value,
        ...(index === 0 ? { separator: true, heading: t('ui.theme') } : {}),
        onSelect: () => {
          post({ type: 'setTheme', theme: option.value });
        },
      }),
    ),
  ];
  return (
    <div className="tbar" role="toolbar" aria-label={t('ui.title', snapshot.fileName)}>
      <h1>{t('ui.title', snapshot.fileName)}</h1>
      <span className="muted">{t('ui.merging', snapshot.incomingRef, snapshot.currentRef)}</span>
      <span className="grow" />
      {busy ? <span className="muted">{t('ui.busy')}</span> : null}
      <span className={`count${done ? ' done' : ''}`} role="status">
        {done ? t('ui.allResolved') : t('ui.unresolved', snapshot.unresolved)}
      </span>
      <button
        type="button"
        title={t('ui.previous.title')}
        disabled={snapshot.total === 0}
        onClick={() => {
          post({ type: 'navigate', direction: 'previous' });
        }}
      >
        {t('ui.previous')}
      </button>
      <button
        type="button"
        title={t('ui.next.title')}
        disabled={snapshot.total === 0}
        onClick={() => {
          post({ type: 'navigate', direction: 'next' });
        }}
      >
        {t('ui.next')}
      </button>
      <button
        type="button"
        title={t('ui.undo.title')}
        disabled={!snapshot.canUndo}
        onClick={() => {
          post({ type: 'undo' });
        }}
      >
        {t('ui.undo')}
      </button>
      <button
        type="button"
        title={t('ui.redo.title')}
        disabled={!snapshot.canRedo}
        onClick={() => {
          post({ type: 'redo' });
        }}
      >
        {t('ui.redo')}
      </button>
      <button
        type="button"
        className={snapshot.canAccept ? 'primary' : undefined}
        title={t('ui.accept.title')}
        disabled={!snapshot.canAccept || busy}
        onClick={() => {
          post({ type: 'acceptMerge' });
        }}
      >
        {t('ui.accept')}
      </button>
      <Menu className="icon" label="⋯" ariaLabel={t('ui.more')} title={t('ui.more.title')} items={items} />
    </div>
  );
}

function applyItems(t: ReturnType<typeof useT>, counts: ApplyCounts, scope: MenuScope, post: Post): MenuItem[] {
  const actions = ACTION_IDS.map(
    (action): MenuItem => ({
      label: t('ui.apply.count', t(ACTION_LABELS[action]), counts[action]),
      disabled: counts[action] === 0,
      onSelect: () => {
        post({ type: 'applyScope', scope, action });
      },
    }),
  );
  return [
    ...actions,
    {
      label: scope === 'sheet' ? t('ui.resetSheet') : t('ui.resetWorkbook'),
      separator: true,
      onSelect: () => {
        post({ type: 'reset', scope });
      },
    },
  ];
}

export function SheetBar(props: { readonly snapshot: Snapshot; readonly post: Post }): ReactNode {
  const t = useT();
  const { snapshot, post } = props;
  return (
    <div className="tbar">
      <div className="tabs" role="tablist" aria-label={t('ui.sheets')}>
        {snapshot.tabs.map((tab) => {
          const active = tab.key === snapshot.activeSheet;
          return (
            <button
              key={tab.key}
              type="button"
              role="tab"
              className={`tab${active ? ' active' : ''}`}
              aria-selected={active}
              aria-label={tab.unresolved > 0 ? t('ui.tab.unresolved', tab.name, tab.unresolved) : t('ui.tab.resolved', tab.name)}
              onClick={() => {
                post({ type: 'selectSheet', key: tab.key });
              }}
            >
              {tab.unresolved > 0 ? `${tab.name} (${tab.unresolved})` : `${tab.name} ✓`}
            </button>
          );
        })}
      </div>
      <span className="grow" />
      <label className="muted">
        <input
          type="checkbox"
          checked={snapshot.showOnlyChanged}
          onChange={(event) => {
            post({ type: 'setShowOnlyChanged', value: event.currentTarget.checked });
          }}
        />{' '}
        {t('ui.showOnlyChanged')}
      </label>
      <span className="sep">·</span>
      <Menu className="menu" label={t('ui.applySheet')} items={applyItems(t, snapshot.sheetApply, 'sheet', post)} />
      <span className="sep">·</span>
      <Menu className="menu" label={t('ui.applyWorkbook')} items={applyItems(t, snapshot.workbookApply, 'workbook', post)} />
    </div>
  );
}
