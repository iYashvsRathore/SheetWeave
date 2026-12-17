import { useMemo, useState, type KeyboardEvent, type ReactNode } from 'react';
import type { ResultLine, SheetView, Snapshot } from '../shared/messages';
import { useT } from './i18n';
import { Cells, type Post } from './Panes';
import { VirtualGrid } from './VirtualGrid';
import { columnWidths, GUTTER_WIDTH } from './virtual';

const MIN_HEIGHT = 96;
const DEFAULT_HEIGHT = 190;
const STEP = 24;

export interface ResultPaneProps {
  readonly snapshot: Snapshot;
  readonly sheet: SheetView;
  readonly post: Post;
  readonly height: number;
}

export function ResultPane(props: ResultPaneProps): ReactNode {
  const t = useT();
  const { snapshot, sheet, post } = props;
  const [top, setTop] = useState(0);
  const remaining = snapshot.tabs.find((tab) => tab.key === sheet.key)?.unresolved ?? 0;
  const widths = useMemo(() => columnWidths(sheet.resultColumns.map((c) => c.header), sheet.resultLines.map((line) => (line.kind === 'row' ? line.cells : null))), [sheet]);
  const sourceWidth = 84;

  const renderLine = (index: number): ReactNode => {
    const line = sheet.resultLines[index] as ResultLine;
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
    if (line.kind === 'placeholder') {
      return (
        <div
          className="placeholder"
          onClick={() => {
            post({ type: 'selectConflict', id: line.conflictId });
          }}
        >
          <span className="sticky">{t('ui.placeholder', line.ordinal, line.total)}</span>
        </div>
      );
    }
    return (
      <div className={`row src-${line.source}`}>
        <div className="rn" role="rowheader" style={{ width: GUTTER_WIDTH }}>
          {line.n}
        </div>
        <div className="cell source" role="gridcell" style={{ width: sourceWidth }}>
          {line.source === 'unchanged' ? null : <span className={`src ${line.source}`}>{t(`ui.source.${line.source}`)}</span>}
        </div>
        <Cells cells={line.cells} widths={widths} />
      </div>
    );
  };

  return (
    <section className="result" aria-label={t('ui.result')} style={{ height: props.height }}>
      <div className="result-head">
        <b>{t('ui.result')}</b>
        <span className="muted">{t('ui.result.preview', sheet.name)}</span>
        <span className="grow" />
        <span className={remaining > 0 ? 'remaining' : 'none'} role="status">
          {remaining > 0 ? t('ui.result.remaining', remaining) : t('ui.result.none')}
        </span>
      </div>
      {sheet.resultAbsent ? (
        <p className="empty muted">{t('ui.result.absent')}</p>
      ) : (
        <VirtualGrid
          label={t('ui.result')}
          letters={['', ...sheet.resultColumns.map((c) => c.letter)]}
          headerTitles={['', ...sheet.resultColumns.map((c) => c.header)]}
          widths={[sourceWidth, ...widths]}
          count={sheet.resultLines.length}
          scrollTop={top}
          onScrollTop={setTop}
          renderLine={renderLine}
        />
      )}
    </section>
  );
}

/** Draggable and keyboard-operable divider above the result pane. */
export function Splitter(props: { readonly height: number; readonly onChange: (height: number) => void; readonly max: number }): ReactNode {
  const t = useT();
  const { height, onChange, max } = props;
  const clamp = (value: number): number => Math.min(max, Math.max(MIN_HEIGHT, value));
  const onKeyDown = (event: KeyboardEvent): void => {
    if (event.key === 'ArrowUp') {
      onChange(clamp(height + STEP));
      event.preventDefault();
    } else if (event.key === 'ArrowDown') {
      onChange(clamp(height - STEP));
      event.preventDefault();
    }
  };
  return (
    <div
      className="splitter"
      role="separator"
      aria-orientation="horizontal"
      aria-label={t('ui.splitter')}
      aria-valuenow={height}
      aria-valuemin={MIN_HEIGHT}
      aria-valuemax={max}
      tabIndex={0}
      onKeyDown={onKeyDown}
      onPointerDown={(event) => {
        const startY = event.clientY;
        const startHeight = height;
        const move = (e: PointerEvent): void => {
          onChange(clamp(startHeight + startY - e.clientY));
        };
        const up = (): void => {
          window.removeEventListener('pointermove', move);
          window.removeEventListener('pointerup', up);
        };
        window.addEventListener('pointermove', move);
        window.addEventListener('pointerup', up);
      }}
    />
  );
}

export const DEFAULT_RESULT_HEIGHT = DEFAULT_HEIGHT;
