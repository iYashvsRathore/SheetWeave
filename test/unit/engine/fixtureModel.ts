import { cellReference, moveFormula, type Cell, type CellValue, type SheetModel, type WorkbookModel } from '../../../src/engine';
import { buildScenarioFiles, scenarioById } from '../../../test/fixtures/generator/index';
import { decodeRef, readWorkbook, type ReadSheet, type ReadValue } from '../fixtures/readback';

/**
 * Test-only bridge from generated fixture files to the engine model. It reads the real `.xlsx`
 * bytes with the independent reader in `readback.ts`; the production reader arrives in phase 3.
 */

function value(raw: ReadValue): CellValue {
  if (typeof raw === 'number') {
    return { type: 'number', value: raw };
  }
  if (typeof raw === 'string') {
    return { type: 'string', value: raw };
  }
  if (typeof raw === 'boolean') {
    return { type: 'boolean', value: raw };
  }
  return { type: 'blank' };
}

function formulaAt(sheet: ReadSheet, ref: string): string | undefined {
  const formula = sheet.formulas.get(ref);
  if (formula?.startsWith('shared:') !== true) {
    return formula;
  }
  const masterRef = sheet.sharedMasters.get(formula.slice('shared:'.length));
  const master = masterRef === undefined ? undefined : sheet.formulas.get(masterRef);
  if (masterRef === undefined || master === undefined) {
    throw new Error(`Shared formula at ${ref} has no master`);
  }
  return moveFormula(master, decodeRef(masterRef), decodeRef(ref));
}

export function sheetModel(sheet: ReadSheet): SheetModel {
  const rows = sheet.rows.map((row, r) =>
    row.map((raw, c): Cell | null => {
      const formula = formulaAt(sheet, cellReference({ row: r, col: c }));
      if (raw === null && formula === undefined) {
        return null;
      }
      return formula === undefined ? { value: value(raw) } : { value: value(raw), formula };
    }),
  );
  return { sheetId: sheet.sheetId, name: sheet.name, rows };
}

export function workbookModel(bytes: Uint8Array): WorkbookModel {
  return { sheets: readWorkbook(bytes).sheets.map(sheetModel) };
}

export interface ScenarioModels {
  readonly base: WorkbookModel | undefined;
  readonly current: WorkbookModel | undefined;
  readonly incoming: WorkbookModel | undefined;
}

const cache = new Map<string, ScenarioModels>();

/** The three versions of a generated scenario as engine models (missing versions are `undefined`). */
export function scenarioModels(id: string): ScenarioModels {
  const cached = cache.get(id);
  if (cached !== undefined) {
    return cached;
  }
  const files = buildScenarioFiles(scenarioById(id));
  const models: ScenarioModels = {
    base: files.base === undefined ? undefined : workbookModel(files.base),
    current: files.current === undefined ? undefined : workbookModel(files.current),
    incoming: files.incoming === undefined ? undefined : workbookModel(files.incoming),
  };
  cache.set(id, models);
  return models;
}
