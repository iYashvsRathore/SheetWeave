import { useMemo, type ReactNode } from 'react';
import type { ActionId, CellView, ConflictView, GridLine, PaneColumn, PaneRow, SheetView, Snapshot, WebviewMessage } from '../shared/messages';
import type { StringKey } from '../shared/strings';
import { useT } from './i18n';
import { VirtualGrid } from './VirtualGrid';
import { columnWidths, GUTTER_WIDTH } from './virtual';

export type Post = (message: WebviewMessage) => void;

type Side = 'incoming' | 'current';

interface SideConfig {
  readonly title: StringKey;
  readonly accept: StringKey;
  readonly both: StringKey;
  readonly combo: StringKey;
  readonly primary: ActionId;
  readonly combination: ActionId;
  readonly accent: string;
}

const SIDES: Readonly<Record<Side, SideConfig>> = {
  incoming: { title: 'ui.incoming', accept: 'ui.acceptIncoming', both: 'ui.bothIncomingFirst', combo: 'ui.comboIncoming', primary: 'incoming', combination: 'combination-incoming-first', accent: 'inc' },
  current: { title: 'ui.current', accept: 'ui.acceptCurrent', both: 'ui.bothCurrentFirst', combo: 'ui.comboCurrent', primary: 'current', combination: 'combination-current-first', accent: 'cur' },
};

export const ACTION_LABELS: Readonly<Record<ActionId, StringKey>> = {
  incoming: 'action.incoming',
  current: 'action.current',
  'combination-incoming-first': 'action.combination-incoming-first',
  'combination-current-first': 'action.combination-current-first',
};

export function Cells(props: { readonly cells: readonly CellView[]; readonly widths: readonly number[] }): ReactNode {
  const t = useT();
  return props.cells.map((cell, i) => (
    <div key={i} role="gridcell" className={`cell${cell.num === true ? ' num' : ''}${cell.m === undefined ? '' : ' chg'}`} style={{ width: props.widths[i] }}>
      {cell.m === undefined ? null : (
        <span className="mk" title={cell.m === '+' ? t('ui.marker.added') : t('ui.marker.changed')} aria-label={cell.m === '+' ? t('ui.marker.added') : t('ui.marker.changed')}>
          {cell.m}
        </span>
      )}
      {cell.t}
    </div>
  ));
}

/** Choice buttons and the Revert link of one conflict. Used by the bars, the pane headers and the structural strip. */
export function ConflictActions(props: { readonly conflict: ConflictView; readonly side: Side; readonly post: Post; readonly focusId?: string }): ReactNode {
  const t = useT();
  const { conflict, side, post } = props;
  const config = SIDES[side];
  const ordinal = `${conflict.ordinal}/${conflict.total}`;
  if (conflict.status !== 'unresolved' && conflict.action !== undefined) {
    const label = t(ACTION_LABELS[conflict.action]);
    return (
      <>
        <span className="state">{conflict.status === 'auto-merged' ? t('ui.autoMergedWith', label) : t('ui.resolvedWith', label)}</span>
        <button
          type="button"
          className="link"
          data-conflict-focus={props.focusId}
          aria-label={t('ui.revert.label', ordinal)}
          onClick={() => {
            post({ type: 'revert', id: conflict.id });
          }}
        >
          {t('ui.revert')}
        </button>
      </>
    );
  }
  return (
    <>
      <button
        type="button"
        data-conflict-focus={props.focusId}
        aria-label={t('ui.forConflict', t(config.accept), ordinal)}
        onClick={() => {
          post({ type: 'resolve', id: conflict.id, action: config.primary });
        }}
      >
        {t(config.accept)}
      </button>
      <button
        type="button"
        aria-label={t('ui.forConflict', t(config.combo), ordinal)}
        onClick={() => {
          post({ type: 'resolve', id: conflict.id, action: config.combination });
        }}
      >
        {t(config.combo)}
      </button>
    </>
  );
}

function PaneHeader(props: { readonly side: Side; readonly snapshot: Snapshot; readonly sheet: SheetView; readonly post: Post }): ReactNode {
  const t = useT();
  const { side, snapshot, sheet, post } = props;
  const config = SIDES[side];
  const ref = side === 'incoming' ? snapshot.incomingRef : snapshot.currentRef;
  const rows = side === 'incoming' ? sheet.incomingRows : sheet.currentRows;
  const selected = snapshot.conflicts.find((c) => c.id === snapshot.selectedConflictId && (c.sheetKey === sheet.key || c.scope === 'file'));
  const chosen = selected?.action;
  const pressed = (action: ActionId): boolean => chosen === action;
  return (
    <div className="pane-head">
      <b className={config.accent}>{t(config.title)}</b>
      <span className="muted">{t('ui.rows', ref, rows ?? 0)}</span>
      <span className="grow" />
      {selected === undefined ? null : (
        <>
          <span className="muted">{t('ui.conflictOf', selected.ordinal, selected.total)}</span>
          <button
            type="button"
            aria-pressed={pressed(config.primary)}
            className={pressed(config.primary) ? 'chosen' : undefined}
            aria-label={t('ui.forConflict', t(config.accept), `${selected.ordinal}/${selected.total}`)}
            onClick={() => {
              post({ type: 'resolve', id: selected.id, action: config.primary });
            }}
          >
            {pressed(config.primary) ? '✓ ' : ''}
            {t(config.accept)}
          </button>
          <button
            type="button"
            aria-pressed={pressed(config.combination)}
            className={pressed(config.combination) ? 'chosen' : undefined}
            aria-label={t('ui.forConflict', t(config.combo), `${selected.ordinal}/${selected.total}`)}
            onClick={() => {
              post({ type: 'resolve', id: selected.id, action: config.combination });
            }}
          >
            {pressed(config.combination) ? '✓ ' : ''}
            {t(config.both)}
          </button>
        </>
      )}
    </div>
  );
}

function PaneRowView(props: { readonly row: PaneRow | null; readonly widths: readonly number[] }): ReactNode {
  const t = useT();
  if (props.row === null) {
    return (
      <div className="filler" aria-hidden="true">
        <span className="rn" style={{ width: GUTTER_WIDTH }} />
        <span className="filler-text">{t('ui.filler')}</span>
      </div>
    );
  }
  return (
    <div className={`row st-${props.row.status}`}>
      <div className="rn" role="rowheader" style={{ width: GUTTER_WIDTH }}>
        {props.row.n}
      </div>
      <Cells cells={props.row.cells} widths={props.widths} />
    </div>
  );
}

export interface PaneProps {
  readonly side: Side;
  readonly snapshot: Snapshot;
  readonly sheet: SheetView;
  readonly post: Post;
  readonly scrollTop: number;
  readonly onScrollTop: (top: number) => void;
}

export function Pane(props: PaneProps): ReactNode {
  const t = useT();
  const { side, snapshot, sheet, post } = props;
  const columns: readonly PaneColumn[] = side === 'incoming' ? sheet.incomingColumns : sheet.currentColumns;
  const lines = sheet.lines;
  const widths = useMemo(() => columnWidths(columns.map((c) => c.header), lines.map((line) => (line.kind === 'row' ? (line[side]?.cells ?? null) : null))), [columns, lines, side]);
  const conflicts = useMemo(() => new Map(snapshot.conflicts.map((c) => [c.id, c])), [snapshot.conflicts]);
  const missing = (side === 'incoming' ? sheet.incomingRows : sheet.currentRows) === undefined;

  const renderLine = (index: number): ReactNode => {
    const line = lines[index] as GridLine;
    if (line.kind === 'fold') {
      return (
        <button
          type="button"
          className="fold"
          aria-label={t('ui.fold.expand', line.count)}
          onClick={() => {
            post({ type: 'toggleFold', id: line.id });
          }}
        >
          <span className="sticky">{t('ui.fold', line.count)}</span>
        </button>
      );
    }
    if (line.kind === 'bar') {
      const conflict = conflicts.get(line.conflictId);
      if (conflict === undefined) {
        return null;
      }
      const selected = snapshot.selectedConflictId === conflict.id;
      return (
        <div
          className={`bar${selected ? ' selected' : ''}`}
          onClick={() => {
            post({ type: 'selectConflict', id: conflict.id });
          }}
        >
          <span className="sticky">
            <span className="bar-label">{t('ui.conflictOf', conflict.ordinal, conflict.total)}</span>
            <ConflictActions conflict={conflict} side={side} post={post} {...(side === 'incoming' ? { focusId: conflict.id } : {})} />
          </span>
        </div>
      );
    }
    return <PaneRowView row={line[side]} widths={widths} />;
  };

  return (
    <section className={`pane pane-${side}`} aria-label={t(SIDES[side].title)}>
      <PaneHeader side={side} snapshot={snapshot} sheet={sheet} post={post} />
      {missing ? (
        <p className="empty muted">{t('ui.noSheetHere')}</p>
      ) : (
        <VirtualGrid
          label={t(SIDES[side].title)}
          letters={columns.map((c) => c.letter)}
          headerTitles={columns.map((c) => c.header)}
          widths={widths}
          count={lines.length}
          scrollTop={props.scrollTop}
          onScrollTop={props.onScrollTop}
          renderLine={renderLine}
        />
      )}
    </section>
  );
}

/** The two panes. They keep their own columns and horizontal scroll, and share the vertical position. */
export function Panes(props: { readonly snapshot: Snapshot; readonly sheet: SheetView; readonly post: Post; readonly scrollTop: number; readonly onScrollTop: (top: number) => void }): ReactNode {
  return (
    <div className="panes">
      <Pane side="incoming" {...props} />
      <Pane side="current" {...props} />
    </div>
  );
}
