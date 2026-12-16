/**
 * Input model for the merge engine. The OOXML reader produces it; the engine never sees XML, files
 * or VS Code. Rows are dense: index 0 is Excel row 1, and a missing cell is `null`.
 */

export type CellValue =
  | { readonly type: 'blank' }
  | { readonly type: 'number'; readonly value: number }
  | { readonly type: 'string'; readonly value: string }
  | { readonly type: 'boolean'; readonly value: boolean }
  | { readonly type: 'error'; readonly value: string };

export interface Cell {
  /** The stored value. For a formula cell this is the cached result, which the engine ignores. */
  readonly value: CellValue;
  /** Formula in A1 notation without the leading `=`, as it applies to this cell (shared formulas expanded). */
  readonly formula?: string;
  /** Opaque style fingerprint that is comparable across versions. Only compared when `compareStyles` is on. */
  readonly style?: string;
}

export type Row = readonly (Cell | null)[];

export interface SheetModel {
  readonly sheetId: number;
  readonly name: string;
  readonly rows: readonly Row[];
}

export interface WorkbookModel {
  readonly sheets: readonly SheetModel[];
}

/** Half-open range of 0-based row indexes. */
export interface Range {
  readonly start: number;
  readonly end: number;
}

export type Version = 'base' | 'current' | 'incoming';
export type Side = 'current' | 'incoming';

export const SIDES: readonly Side[] = ['current', 'incoming'];

export function otherSide(side: Side): Side {
  return side === 'current' ? 'incoming' : 'current';
}

export interface DiffOptions {
  /** Sheet name (in any version) → header text of the column used to align rows. */
  readonly keyColumns?: Readonly<Record<string, string>>;
  /** Treat style-only changes as changes. Default `false`. */
  readonly compareStyles?: boolean;
}
