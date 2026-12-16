import {
  displayText,
  type Cell,
  type DiffOptions,
  type MergeSession,
  type SheetModel,
  type SheetResult,
  type WorkbookModel,
  type WorkbookResult,
  buildResult,
  createSession,
  diffWorkbook,
} from '../../../src/engine';

/** Compact cell input for hand-built models: a value, `{ f }` for a formula, `{ v, s }` for a styled value. */
export type In = string | number | boolean | null | { readonly f: string; readonly v?: number } | { readonly v: string | number; readonly s: string } | { readonly e: string };

export function cell(input: In): Cell | null {
  if (input === null) {
    return null;
  }
  if (typeof input === 'string') {
    return { value: { type: 'string', value: input } };
  }
  if (typeof input === 'number') {
    return { value: { type: 'number', value: input } };
  }
  if (typeof input === 'boolean') {
    return { value: { type: 'boolean', value: input } };
  }
  if ('f' in input) {
    return { value: input.v === undefined ? { type: 'blank' } : { type: 'number', value: input.v }, formula: input.f };
  }
  if ('e' in input) {
    return { value: { type: 'error', value: input.e } };
  }
  return { value: typeof input.v === 'string' ? { type: 'string', value: input.v } : { type: 'number', value: input.v }, style: input.s };
}

export function sheet(name: string, sheetId: number, rows: readonly (readonly In[])[]): SheetModel {
  return { name, sheetId, rows: rows.map((r) => r.map(cell)) };
}

export function book(...sheets: SheetModel[]): WorkbookModel {
  return { sheets };
}

export function session(base: WorkbookModel | undefined, current: WorkbookModel | undefined, incoming: WorkbookModel | undefined, autoMergeOneSided = false, options: DiffOptions = {}): MergeSession {
  return createSession(diffWorkbook(base, current, incoming, options), { autoMergeOneSided });
}

/** Display text of a cell; with `formulas`, formula cells show `=formula` instead of their cached result. */
function text(c: Cell | null, formulas: boolean): string {
  return formulas && c?.formula !== undefined ? `=${c.formula}` : displayText(c);
}

/** Result rows as arrays of display text; placeholders become `['⚠']`. */
export function table(result: SheetResult, formulas = false): string[][] {
  return result.rows.map((row, r) => (row.kind === 'placeholder' ? ['⚠'] : result.columns.map((_, c) => text(result.cell(r, c), formulas))));
}

export function merged(result: WorkbookResult): readonly SheetResult[] {
  if (result.kind !== 'merge') {
    throw new Error(`Expected a merged workbook, got ${result.kind}`);
  }
  return result.sheets;
}

export function resultSheet(s: MergeSession, name: string, policy: 'placeholder' | 'current' = 'placeholder'): SheetResult {
  const found = merged(buildResult(s, policy)).find((r) => r.name === name);
  if (found === undefined) {
    throw new Error(`No result sheet ${name}`);
  }
  return found;
}

/** Model rows of one version as display text, for comparing result slices. */
export function versionTable(model: WorkbookModel | undefined, name: string, formulas = false): string[][] {
  const found = model?.sheets.find((s) => s.name === name);
  if (found === undefined) {
    throw new Error(`No sheet ${name}`);
  }
  return found.rows.map((row) => row.map((c) => text(c, formulas)));
}
