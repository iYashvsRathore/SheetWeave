import type { CellView } from '../shared/messages';

export const ROW_HEIGHT = 24;
export const HEADER_HEIGHT = 26;
export const GUTTER_WIDTH = 56;
const DEFAULT_VIEWPORT = 600;
const CHAR_WIDTH = 7.5;
const MIN_WIDTH = 56;
const MAX_WIDTH = 280;
const SAMPLE_LINES = 2000;

export interface Range {
  readonly start: number;
  readonly end: number;
}

/** Lines to render for a scroll position, with a few lines of overscan on both sides. */
export function visibleRange(scrollTop: number, viewport: number, count: number, overscan = 6): Range {
  const height = viewport > 0 ? viewport : DEFAULT_VIEWPORT;
  const first = Math.floor(Math.max(0, scrollTop) / ROW_HEIGHT);
  const last = Math.ceil((Math.max(0, scrollTop) + height) / ROW_HEIGHT);
  return { start: Math.max(0, first - overscan), end: Math.min(count, last + overscan) };
}

/** Column widths from the header text and the first rows, so wide values are readable without a layout pass. */
export function columnWidths(headers: readonly string[], rows: readonly (readonly CellView[] | null)[]): number[] {
  const widths = headers.map((h) => Math.max(h.length, 3));
  const limit = Math.min(rows.length, SAMPLE_LINES);
  for (let r = 0; r < limit; r++) {
    const cells = rows[r];
    if (cells === null || cells === undefined) {
      continue;
    }
    cells.forEach((cell, c) => {
      widths[c] = Math.max(widths[c] ?? 0, cell.t.length + 2);
    });
  }
  return widths.map((chars) => Math.min(MAX_WIDTH, Math.max(MIN_WIDTH, Math.round(chars * CHAR_WIDTH + 16))));
}
