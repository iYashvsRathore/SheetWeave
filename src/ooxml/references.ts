import { formatReference, quoteSheetName, transformFormula, type CellCoords, type Coord, type FormulaToken, type Reference } from '../engine';
import type { AxisMap, SheetLayout } from './layout';

/**
 * Re-targets references when rows and columns move: formulas, range lists (`sqref`) and single
 * references. A reference whose cells are gone is reported, never silently turned into `#REF!`.
 */

export interface TargetSheet {
  readonly layout: SheetLayout;
  /** Prefix to write for references to this sheet (`Orders`, `'Q3 Final'`), or `undefined` to keep the original. */
  readonly prefix: string | undefined;
  /** False when the sheet is not part of the target workbook. */
  readonly present: boolean;
}

export interface RefResolver {
  /** The sheet a reference points to: `undefined` name means the formula's own sheet. */
  sheet(name: string | undefined): TargetSheet | undefined;
  /** True when external (`[1]`) and 3D references may be kept as written. */
  readonly keepExternal: boolean;
  /** True when no sheet in the workbook moves, so 3D references stay valid. */
  readonly stableLayout: boolean;
}

export type RefIssue = 'reference-removed' | 'sheet-removed' | 'unsupported-reference';

export interface Retargeted {
  readonly text: string;
  readonly changed: boolean;
  readonly issues: readonly RefIssue[];
  readonly names: readonly string[];
  readonly tables: readonly string[];
}

function mapCoord(axis: AxisMap, coord: Coord): Coord | undefined {
  const index = axis.index(coord.index);
  return index === undefined ? undefined : { absolute: coord.absolute, index };
}

function mapCell(layout: SheetLayout, cell: CellCoords): CellCoords | undefined {
  const row = mapCoord(layout.rows, cell.row);
  const col = mapCoord(layout.cols, cell.col);
  return row === undefined || col === undefined ? undefined : { row, col };
}

function mapSpan(axis: AxisMap, from: Coord, to: Coord): [Coord, Coord] | undefined {
  const span = axis.span(from.index, to.index);
  if (span === undefined) {
    return undefined;
  }
  const forward = from.index <= to.index;
  return [
    { absolute: from.absolute, index: forward ? span[0] : span[1] },
    { absolute: to.absolute, index: forward ? span[1] : span[0] },
  ];
}

export function mapReference(layout: SheetLayout, ref: Reference): Reference | undefined {
  switch (ref.kind) {
    case 'cell': {
      const cell = mapCell(layout, ref);
      return cell === undefined ? undefined : { kind: 'cell', ...cell };
    }
    case 'area': {
      const rows = mapSpan(layout.rows, ref.from.row, ref.to.row);
      const cols = mapSpan(layout.cols, ref.from.col, ref.to.col);
      return rows === undefined || cols === undefined ? undefined : { kind: 'area', from: { row: rows[0], col: cols[0] }, to: { row: rows[1], col: cols[1] } };
    }
    case 'rows': {
      const rows = mapSpan(layout.rows, ref.from, ref.to);
      return rows === undefined ? undefined : { kind: 'rows', from: rows[0], to: rows[1] };
    }
    case 'cols': {
      const cols = mapSpan(layout.cols, ref.from, ref.to);
      return cols === undefined ? undefined : { kind: 'cols', from: cols[0], to: cols[1] };
    }
  }
}

function sameReference(a: Reference, b: Reference): boolean {
  return formatReference(a) === formatReference(b);
}

/** Re-targets every reference in an A1 formula. */
export function retargetFormula(formula: string, resolver: RefResolver): Retargeted {
  const issues: RefIssue[] = [];
  const names: string[] = [];
  const tables: string[] = [];
  let changed = false;
  const text = transformFormula(formula, (token: FormulaToken, original) => {
    if (token.kind === 'structured') {
      tables.push(token.table);
      return original;
    }
    const prefix = token.prefix;
    if (prefix?.external !== undefined) {
      if (!resolver.keepExternal) {
        issues.push('unsupported-reference');
      }
      return original;
    }
    if (prefix?.lastSheet !== undefined) {
      if (!resolver.stableLayout || !resolver.keepExternal) {
        issues.push('unsupported-reference');
      }
      return original;
    }
    const target = resolver.sheet(prefix?.sheet);
    if (token.kind === 'name') {
      names.push(token.name);
      if (prefix === undefined || target === undefined) {
        return original;
      }
      if (!target.present) {
        issues.push('sheet-removed');
        return original;
      }
      if (target.prefix !== undefined && `${target.prefix}!` !== prefix.text) {
        changed = true;
        return `${target.prefix}!${token.name}`;
      }
      return original;
    }
    if (target === undefined) {
      // A sheet the source version does not have: the formula is already broken there. Keep it.
      return original;
    }
    if (!target.present) {
      issues.push('sheet-removed');
      return original;
    }
    const mapped = mapReference(target.layout, token.reference);
    const formatted = mapped === undefined ? undefined : formatReference(mapped);
    if (mapped === undefined || formatted === undefined) {
      issues.push('reference-removed');
      return original;
    }
    const newPrefix = prefix === undefined ? '' : target.prefix === undefined ? prefix.text : `${target.prefix}!`;
    if (!sameReference(mapped, token.reference) || newPrefix !== (prefix?.text ?? '')) {
      changed = true;
      return newPrefix + formatted;
    }
    return original;
  });
  return { text, changed, issues, names, tables };
}

/** Re-targets a single reference or range written without a sheet (`A1`, `A1:B2`, `C:C`). */
export function retargetRef(ref: string, layout: SheetLayout): { text: string | undefined; changed: boolean } {
  const state = { removed: false, changed: false };
  const text = transformFormula(ref, (token, original) => {
    if (token.kind !== 'reference' || token.prefix !== undefined) {
      return original;
    }
    const mapped = mapReference(layout, token.reference);
    const formatted = mapped === undefined ? undefined : formatReference(mapped);
    if (mapped === undefined || formatted === undefined) {
      state.removed = true;
      return original;
    }
    if (formatted !== original) {
      state.changed = true;
    }
    return formatted;
  });
  return { text: state.removed ? undefined : text, changed: state.changed };
}

/**
 * Re-targets a space-separated range list (`sqref`). Ranges whose cells are all gone are dropped;
 * `undefined` means the whole list is gone.
 */
export function retargetSqref(sqref: string, layout: SheetLayout): { text: string | undefined; changed: boolean; dropped: number } {
  const kept: string[] = [];
  let changed = false;
  let dropped = 0;
  for (const part of sqref.trim().split(/\s+/).filter((p) => p !== '')) {
    const mapped = retargetRef(part, layout);
    if (mapped.text === undefined) {
      dropped++;
      changed = true;
    } else {
      kept.push(mapped.text);
      changed ||= mapped.changed;
    }
  }
  return { text: kept.length === 0 ? undefined : kept.join(' '), changed, dropped };
}

/** The prefix a renamed sheet needs in formulas. */
export function sheetPrefix(name: string): string {
  return quoteSheetName(name);
}
