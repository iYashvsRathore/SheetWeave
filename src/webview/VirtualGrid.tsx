import { useEffect, useLayoutEffect, useRef, useState, type ReactNode } from 'react';
import { GUTTER_WIDTH, HEADER_HEIGHT, ROW_HEIGHT, visibleRange } from './virtual';

export interface VirtualGridProps {
  readonly label: string;
  /** Column letters for the frozen header. */
  readonly letters: readonly string[];
  readonly headerTitles: readonly string[];
  readonly widths: readonly number[];
  readonly count: number;
  /** Shared vertical position, so two panes scroll together. */
  readonly scrollTop: number;
  readonly onScrollTop: (top: number) => void;
  readonly renderLine: (index: number) => ReactNode;
}

/** A scrolling grid that renders only the lines in view. Every line has the same height. */
export function VirtualGrid(props: VirtualGridProps): ReactNode {
  const { label, letters, headerTitles, widths, count, scrollTop, onScrollTop, renderLine } = props;
  const scroller = useRef<HTMLDivElement>(null);
  const [top, setTop] = useState(0);
  const [viewport, setViewport] = useState(0);
  const width = GUTTER_WIDTH + widths.reduce((sum, w) => sum + w, 0);

  useLayoutEffect(() => {
    const element = scroller.current;
    if (element !== null && element.scrollTop !== scrollTop) {
      element.scrollTop = scrollTop;
      setTop(scrollTop);
    }
  }, [scrollTop]);

  useEffect(() => {
    const element = scroller.current;
    if (element === null) {
      return undefined;
    }
    setViewport(element.clientHeight);
    if (typeof ResizeObserver === 'undefined') {
      return undefined;
    }
    const observer = new ResizeObserver(() => {
      setViewport(element.clientHeight);
    });
    observer.observe(element);
    return () => {
      observer.disconnect();
    };
  }, []);

  const range = visibleRange(top, viewport, count);
  const lines: ReactNode[] = [];
  for (let i = range.start; i < range.end; i++) {
    lines.push(
      <div key={i} className="line" role="row" aria-rowindex={i + 2} style={{ top: HEADER_HEIGHT + i * ROW_HEIGHT, width, height: ROW_HEIGHT }}>
        {renderLine(i)}
      </div>,
    );
  }

  return (
    <div
      ref={scroller}
      className="scroller"
      role="grid"
      aria-label={label}
      aria-rowcount={count + 1}
      aria-colcount={letters.length + 1}
      onScroll={(event) => {
        const next = event.currentTarget.scrollTop;
        setTop(next);
        onScrollTop(next);
      }}
    >
      <div className="canvas" style={{ width, height: HEADER_HEIGHT + count * ROW_HEIGHT }}>
        <div className="grid-head" role="row" aria-rowindex={1} style={{ width, height: HEADER_HEIGHT }}>
          <div className="gutter" role="columnheader" style={{ width: GUTTER_WIDTH }} />
          {letters.map((letter, i) => (
            <div key={i} className="colhead" role="columnheader" title={headerTitles[i]} style={{ width: widths[i] }}>
              {letter}
            </div>
          ))}
        </div>
        {lines}
      </div>
    </div>
  );
}
