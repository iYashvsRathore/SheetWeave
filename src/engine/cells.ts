import { toR1C1, type CellPosition } from './formula';
import type { Cell, Row } from './model';

/**
 * Comparison keys for cells. Two cells are equal when their keys are equal: same type and value,
 * or the same formula in R1C1 form (the cached result is ignored because Excel recalculates it).
 * Style-only differences count only when `compareStyles` is on.
 */
export interface CellKeyContext {
  readonly compareStyles: boolean;
  /** Maps this version's column index to the unified column index for formula comparison. */
  readonly mapColumn?: (col: number) => number;
}

export function cellKey(cell: Cell | null | undefined, position: CellPosition, context: CellKeyContext): string {
  if (cell === null || cell === undefined) {
    return '';
  }
  let key: string;
  if (cell.formula !== undefined) {
    key = `f${toR1C1(cell.formula, position, context.mapColumn)}`;
  } else {
    const value = cell.value;
    switch (value.type) {
      case 'blank':
        key = '';
        break;
      case 'number':
        key = `n${String(value.value)}`;
        break;
      case 'string':
        key = `s${value.value}`;
        break;
      case 'boolean':
        key = value.value ? 'b1' : 'b0';
        break;
      case 'error':
        key = `e${value.value}`;
        break;
    }
  }
  if (context.compareStyles && cell.style !== undefined && cell.style !== '') {
    key += `\u0002${cell.style}`;
  }
  return key;
}

/** Text shown for a cell value (no number formatting). Used for header matching and key values. */
export function displayText(cell: Cell | null | undefined): string {
  if (cell === null || cell === undefined) {
    return '';
  }
  const value = cell.value;
  switch (value.type) {
    case 'blank':
      return '';
    case 'boolean':
      return value.value ? 'TRUE' : 'FALSE';
    case 'number':
      return String(value.value);
    case 'string':
    case 'error':
      return value.value;
  }
}

/** Header text normalised for matching: trimmed and case-insensitive, as Excel table headers are. */
export function headerKey(cell: Cell | null | undefined): string {
  return displayText(cell).trim().toLowerCase();
}

/** Number of columns in use: one past the last non-empty cell in any row. */
export function sheetWidth(rows: readonly Row[]): number {
  let width = 0;
  for (const row of rows) {
    for (let c = row.length - 1; c >= width; c--) {
      if (row[c] !== null && row[c] !== undefined) {
        width = c + 1;
        break;
      }
    }
  }
  return width;
}
