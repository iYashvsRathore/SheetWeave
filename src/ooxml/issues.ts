import type { BlockerCode } from '../engine';

/**
 * Why the merged workbook cannot be written. Each blocker names the sheet, cell or part so the user
 * can fix it in Excel. Details are structural (sheet names, cell references, defined-name and table
 * names, part names) and never contain cell values or formulas.
 */
export type WriteBlockerCode =
  | BlockerCode
  /** A formula, name, chart series or setting refers to cells the merge removes. */
  | 'reference-removed'
  /** A formula refers to a sheet the merge removes. */
  | 'sheet-removed'
  /** External or 3D references copied from another version, which cannot be re-targeted safely. */
  | 'unsupported-reference'
  /** A formula copied from another version uses a defined name or table the result does not have. */
  | 'missing-name'
  /** An array formula or data table would be split or resized by the merge. */
  | 'array-formula-split'
  /** Merged cells would be split or resized by the merge. */
  | 'merged-cells-split'
  /** A pivot table's output area would be changed or moved by the merge. */
  | 'pivot-area-changed'
  /** A note (comment) is on a cell the merge removes. */
  | 'note-removed'
  /** A hyperlink is on a cell the merge removes. */
  | 'hyperlink-removed'
  /** Threaded comments on a sheet whose rows or columns move. */
  | 'threaded-comments-moved'
  /** A table's header row or columns would change. */
  | 'table-changed'
  /** A sheet copied from incoming has a table whose name is already used. */
  | 'table-name-conflict'
  /** A part that cannot be copied or moved safely (pivot table on an added or deleted sheet, controls, scenarios). */
  | 'unsupported-part'
  /** Cell metadata (dynamic array or rich value) copied from another version. */
  | 'unsupported-cell-metadata'
  /** Incoming changed something outside the cell data that the writer cannot merge; it would be lost. */
  | 'incoming-change';

/** What incoming changed outside cell data. */
export type IncomingChange =
  | 'vba'
  | 'defined-names'
  | 'style-definitions'
  | 'workbook-settings'
  | 'workbook-part'
  | 'sheet-order'
  | 'sheet-visibility'
  | 'sheet-settings'
  | 'sheet-view'
  | 'column-format'
  | 'row-format'
  | 'merged-cells'
  | 'conditional-formatting'
  | 'data-validation'
  | 'hyperlinks'
  | 'autofilter'
  | 'table'
  | 'drawing'
  | 'chart'
  | 'notes'
  | 'comments'
  | 'pivot-table'
  | 'pivot-cache';

export interface WriteBlocker {
  readonly code: WriteBlockerCode;
  readonly sheet?: string | undefined;
  readonly cell?: string | undefined;
  readonly part?: string | undefined;
  readonly change?: IncomingChange;
  /** A defined-name, table or column header name. */
  readonly name?: string | undefined;
}

export function blockerKey(b: WriteBlocker): string {
  return [b.code, b.sheet ?? '', b.cell ?? '', b.part ?? '', b.change ?? '', b.name ?? ''].join('\u0001');
}
