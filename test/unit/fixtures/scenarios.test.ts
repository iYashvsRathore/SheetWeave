import { strFromU8 } from 'fflate';
import { describe, expect, it } from 'vitest';
import { buildScenarioFiles, expectedStages, SCENARIOS, scenarioById } from '../../../test/fixtures/generator/index';
import { decompressVba } from '../../../test/fixtures/generator/vba';
import { buildWorkbook, describeWorkbook } from '../../../test/fixtures/generator/workbook';
import { attr, child, children, packageProblems, readCfb, readWorkbook, relationships, type ReadSheet, type ReadValue } from './readback';

const fastScenarios = SCENARIOS.filter((s) => s.inSampleRepo);

function sides(id: string) {
  const files = buildScenarioFiles(scenarioById(id));
  const read = (side: 'base' | 'current' | 'incoming') => {
    const data = files[side];
    if (data === undefined) {
      throw new Error(`${id} has no ${side}`);
    }
    return readWorkbook(data);
  };
  return { files, read };
}

const sheetNamed = (sheets: readonly ReadSheet[], name: string): ReadSheet => {
  const found = sheets.find((s) => s.name === name);
  if (found === undefined) {
    throw new Error(`No sheet ${name}`);
  }
  return found;
};
const column = (sheet: ReadSheet, col: number): ReadValue[] => sheet.rows.map((r) => r[col] ?? null);

describe.each(fastScenarios.map((s) => [s.id, s] as const))('scenario %s', (_id, scenario) => {
  const files = buildScenarioFiles(scenario);
  const versions = scenario.build();

  it('produces consistent, well-formed packages', () => {
    for (const data of Object.values(files)) {
      expect(packageProblems(data)).toEqual([]);
    }
  });

  it('matches its own description when read back', () => {
    for (const side of ['base', 'current', 'incoming'] as const) {
      const spec = versions[side];
      const data = files[side];
      expect(data === undefined).toBe(spec === undefined);
      if (spec === undefined || data === undefined) {
        continue;
      }
      const description = describeWorkbook(spec);
      const read = readWorkbook(data);
      expect(read.sheets.map((s) => [s.name, s.sheetId, s.rows.length])).toEqual(description.sheets.map((s) => [s.name, s.sheetId, s.lastRow]));
    }
  });

  it('is deterministic', () => {
    const again = buildScenarioFiles(scenario);
    expect(Object.keys(again)).toEqual(Object.keys(files));
    for (const [side, data] of Object.entries(files)) {
      expect(again[side as keyof typeof again]).toEqual(data);
    }
  });
});

describe('acceptance scenario', () => {
  const { read } = sides('acceptance-append');
  const base = sheetNamed(read('base').sheets, 'Orders');
  const current = sheetNamed(read('current').sheets, 'Orders');
  const incoming = sheetNamed(read('incoming').sheets, 'Orders');

  it('has 100, 120 and 110 data rows', () => {
    expect([base.rows.length - 1, current.rows.length - 1, incoming.rows.length - 1]).toEqual([100, 120, 110]);
  });

  it('keeps the first 100 rows identical and appends distinct rows', () => {
    expect(current.rows.slice(0, 101)).toEqual(base.rows);
    expect(incoming.rows.slice(0, 101)).toEqual(base.rows);
    expect(column(current, 0).slice(101)).toEqual(Array.from({ length: 20 }, (_, i) => `ORD-${3101 + i}`));
    expect(column(incoming, 0).slice(101)).toEqual(Array.from({ length: 10 }, (_, i) => `ORD-${2101 + i}`));
  });

  it('uses the values shown in the mockup', () => {
    expect(base.rows[0]).toEqual(['Order ID', 'Customer', 'Amount']);
    expect(base.rows[100]).toEqual(['ORD-1100', 'Asha Traders', 4200]);
    expect(incoming.rows.slice(101, 103)).toEqual([['ORD-2101', 'Nova Retail', 1850], ['ORD-2102', 'Kite Foods', 990]]);
    expect(current.rows.slice(101, 103)).toEqual([['ORD-3101', 'Blue Peak', 7300], ['ORD-3102', 'Zen Labs', 2450]]);
    expect(current.rows[111]).toEqual(['ORD-3111', 'Orbit Co', 560]);
  });
});

describe('edge-case scenarios', () => {
  it('three-sheets conflicts on Orders, Customers and Summary', () => {
    const { read } = sides('three-sheets');
    const [base, current, incoming] = [read('base'), read('current'), read('incoming')];
    for (const wb of [base, current, incoming]) {
      expect(wb.sheets.map((s) => s.name)).toEqual(['Orders', 'Customers', 'Summary']);
    }
    const customers = (wb: typeof base) => sheetNamed(wb.sheets, 'Customers');
    expect(customers(base).rows[5]?.[3]).not.toBe(15000);
    expect(customers(current).rows[5]?.[3]).toBe(15000);
    expect(customers(incoming).rows[5]?.[3]).toBe(20000);
    expect(column(customers(current), 0)).not.toContain('CUST-012');
    expect(customers(incoming).rows[12]).toEqual(expect.arrayContaining(['CUST-012', 'Nairobi']));
    const summary = (wb: typeof base) => sheetNamed(wb.sheets, 'Summary');
    expect(summary(base).formulas.get('B3')).toBe('SUM(Orders!C2:C101)');
    expect(summary(current).formulas.get('B3')).toBe('SUM(Orders!C2:C121)');
    expect(summary(incoming).formulas.get('B3')).toBe('SUM(Orders!C2:C111)');
    expect(summary(incoming).rows[4]).toEqual(['Report owner', 'Finance APAC']);
  });

  it('same-cell edits Budget!D5 differently on each side', () => {
    const { read } = sides('same-cell');
    expect(['base', 'current', 'incoming'].map((s) => read(s as 'base').sheets[0]?.rows[4]?.[3])).toEqual([45000, 52000, 48000]);
  });

  it('delete-vs-edit deletes and edits the same rows on opposite sides', () => {
    const { read } = sides('delete-vs-edit');
    const ids = (side: 'base' | 'current' | 'incoming') => column(read(side).sheets[0] as ReadSheet, 0);
    expect(ids('current')).not.toContain('SKU-0007');
    expect(ids('incoming')).not.toContain('SKU-0011');
    const incoming = read('incoming').sheets[0] as ReadSheet;
    expect(incoming.rows.find((r) => r[0] === 'SKU-0007')?.[2]).toBe(999);
    const current = read('current').sheets[0] as ReadSheet;
    expect(current.rows.find((r) => r[0] === 'SKU-0011')?.[3]).toBe('Aisle 12');
  });

  it('renamed-sheet keeps sheet IDs while names change', () => {
    const { read } = sides('renamed-sheet');
    const shape = (side: 'base' | 'current' | 'incoming') => read(side).sheets.map((s) => `${s.sheetId}:${s.name}`);
    expect(shape('base')).toEqual(['1:Q3', '2:Notes', '3:Archive']);
    expect(shape('current')).toEqual(['1:Q3 Final', '2:Comments']);
    expect(shape('incoming')).toEqual(['1:Q3', '2:Remarks', '3:Archive', '4:Q4']);
  });

  it('inserted-column adds a header between existing columns', () => {
    const { read } = sides('inserted-column');
    expect(read('base').sheets[0]?.rows[0]).toEqual(['ID', 'Name', 'Salary']);
    expect(read('incoming').sheets[0]?.rows[0]).toEqual(['ID', 'Name', 'Department', 'Salary']);
    expect(read('current').sheets[0]?.rows[4]).toEqual([4, 'Omar', 61000]);
  });

  it('duplicate-rows keeps repeated identical rows', () => {
    const { read } = sides('duplicate-rows');
    const logins = (side: 'base' | 'current' | 'incoming') => (read(side).sheets[0] as ReadSheet).rows.filter((r) => r[1] === 'Login').length;
    expect([logins('base'), logins('current'), logins('incoming')]).toEqual([3, 4, 2]);
  });

  it('add-add has no base and modify-delete has no incoming', () => {
    expect(Object.keys(sides('add-add').files)).toEqual(['current', 'incoming']);
    expect(Object.keys(sides('modify-delete').files)).toEqual(['base', 'current']);
    expect(expectedStages(scenarioById('add-add').build())).toEqual([2, 3]);
    expect(expectedStages(scenarioById('modify-delete').build())).toEqual([1, 2]);
    expect(expectedStages(scenarioById('same-cell').build())).toEqual([1, 2, 3]);
  });

  it('rejects unknown scenario ids', () => {
    expect(() => scenarioById('nope')).toThrow(/Unknown scenario/);
  });
});

describe('rich-features workbook', () => {
  const { read } = sides('rich-features');
  const wb = read('base');
  const parts = Object.keys(wb.parts);

  it('contains chart, pivot, table, macro, calcChain and style parts', () => {
    expect(parts).toEqual(
      expect.arrayContaining([
        'xl/charts/chart1.xml',
        'xl/drawings/drawing1.xml',
        'xl/pivotTables/pivotTable1.xml',
        'xl/pivotCache/pivotCacheDefinition1.xml',
        'xl/pivotCache/pivotCacheRecords1.xml',
        'xl/tables/table1.xml',
        'xl/vbaProject.bin',
        'xl/calcChain.xml',
        'xl/styles.xml',
      ]),
    );
    const types = strFromU8(wb.parts['[Content_Types].xml'] as Uint8Array);
    expect(types).toContain('application/vnd.ms-excel.sheet.macroEnabled.main+xml');
    expect(relationships(wb.parts, 'xl/workbook.xml').map((r) => r.type)).toContain('http://schemas.microsoft.com/office/2006/relationships/vbaProject');
  });

  it('lists exactly the formula cells in calcChain', () => {
    const chain = children(child(wb.xml('xl/calcChain.xml'), 'calcChain'), 'c').map((c) => `${attr(c, 'i') ?? ''}!${attr(c, 'r') ?? ''}`);
    const formulas = wb.sheets.flatMap((s) => [...s.formulas.keys()].map((ref) => `${s.sheetId}!${ref}`));
    expect(chain.sort()).toEqual(formulas.sort());
    expect(formulas.length).toBe(100 + 5);
    const orders = sheetNamed(wb.sheets, 'Orders');
    expect(orders.formulas.get('E2')).toBe('ROUND(D2*0.2,2)');
    expect(orders.formulas.get('E3')).toBe('shared:0');
  });

  it('has a pivot cache consistent with the source data', () => {
    const def = child(wb.xml('xl/pivotCache/pivotCacheDefinition1.xml'), 'pivotCacheDefinition');
    expect(attr(child(child(def, 'cacheSource'), 'worksheetSource'), 'ref')).toBe('A1:E101');
    expect(attr(def, 'recordCount')).toBe('100');
    expect(children(child(wb.xml('xl/pivotCache/pivotCacheRecords1.xml'), 'pivotCacheRecords'), 'r')).toHaveLength(100);
    const pivot = sheetNamed(wb.sheets, 'Pivot');
    const orders = sheetNamed(wb.sheets, 'Orders');
    const total = orders.rows.slice(1).reduce((s, r) => s + Number(r[3]), 0);
    expect(pivot.rows[2]?.slice(0, 2)).toEqual(['Row Labels', 'Sum of Amount']);
    expect(column(pivot, 0).slice(3, 7)).toEqual(['East', 'North', 'South', 'West']);
    expect(pivot.rows[7]).toEqual(['Grand Total', total]);
    expect(attr(child(child(wb.xml('xl/pivotTables/pivotTable1.xml'), 'pivotTableDefinition'), 'location'), 'ref')).toBe('A3:B8');
  });

  it('has a table whose columns match the header row', () => {
    const table = child(wb.xml('xl/tables/table1.xml'), 'table');
    const names = children(child(table, 'tableColumns'), 'tableColumn').map((c) => attr(c, 'name'));
    expect(names).toEqual(sheetNamed(wb.sheets, 'Customers').rows[0]);
  });

  it('embeds a VBA project whose module source decompresses', () => {
    const streams = readCfb(wb.parts['xl/vbaProject.bin'] as Uint8Array);
    expect([...streams.keys()].filter((k) => k.startsWith('VBA/')).sort()).toEqual(
      ['VBA/Module1', 'VBA/Sheet1', 'VBA/Sheet2', 'VBA/Sheet3', 'VBA/Sheet4', 'VBA/ThisWorkbook', 'VBA/_VBA_PROJECT', 'VBA/dir'].sort(),
    );
    const source = new TextDecoder().decode(decompressVba(streams.get('VBA/Module1') as Uint8Array));
    expect(source).toContain('Public Function OrderCount() As Long');
    const sheetXml = strFromU8(wb.parts[sheetNamed(wb.sheets, 'Orders').part] as Uint8Array);
    expect(sheetXml).toContain('<sheetPr codeName="Sheet1"/>');
  });

  it('keeps chart, pivot and macros identical on every side while data differs', () => {
    const current = read('current');
    const incoming = read('incoming');
    for (const part of ['xl/vbaProject.bin', 'xl/pivotTables/pivotTable1.xml', 'xl/styles.xml']) {
      expect(current.parts[part]).toEqual(wb.parts[part]);
      expect(incoming.parts[part]).toEqual(wb.parts[part]);
    }
    expect(sheetNamed(current.sheets, 'Orders').rows).toHaveLength(106);
    expect(sheetNamed(incoming.sheets, 'Orders').rows).toHaveLength(104);
    expect(sheetNamed(incoming.sheets, 'Orders').rows[5]?.[3]).toBe(9990);
  });
});

describe('large scenario', () => {
  it('has 50,000 data rows in the base', () => {
    const scenario = scenarioById('large-50k');
    const versions = scenario.build();
    expect(versions.base?.sheets[0]?.rows.length).toBe(50_001);
    expect(versions.current?.sheets[0]?.rows.length).toBe(50_501);
    expect(versions.incoming?.sheets[0]?.rows.length).toBe(50_291);
    expect(scenario.inSampleRepo).toBe(false);
  });
});

describe('workbook writer validation', () => {
  const rows = [['A']];
  it('rejects invalid specs', () => {
    expect(() => buildWorkbook({ sheets: [] })).toThrow(/at least one sheet/);
    expect(() => buildWorkbook({ sheets: [{ name: 'A', sheetId: 1, rows }, { name: 'a', sheetId: 2, rows }] })).toThrow(/Duplicate sheet/);
    expect(() => buildWorkbook({ sheets: [{ name: 'Bad/Name', sheetId: 1, rows }] })).toThrow(/Invalid sheet name/);
    expect(() => buildWorkbook({ sheets: [{ name: 'A', sheetId: 1, rows }], vbaModules: [] })).toThrow(/codeName/);
    expect(() => buildWorkbook({ sheets: [{ name: 'A', sheetId: 1, rows: [[Number.NaN]] }] })).toThrow(/Non-finite/);
    expect(() => buildWorkbook({ sheets: [{ name: 'A', sheetId: 1, rows, table: { name: 'T', ref: 'A1' } }] })).toThrow(/Invalid table ref/);
    expect(() => buildWorkbook({ sheets: [{ name: 'A', sheetId: 1, rows: [[1]], table: { name: 'T', ref: 'A1:A2' } }] })).toThrow(/text header/);
    expect(() =>
      buildWorkbook({ sheets: [{ name: 'A', sheetId: 1, rows, pivot: { name: 'P', sourceSheet: 'Missing', sourceLastRow: 1, sourceLastCol: 0, rowField: 0, dataField: 0, at: { row: 0, col: 2 } } }] }),
    ).toThrow(/Pivot source sheet/);
  });

  it('writes booleans, formula string results and whitespace-preserving strings', () => {
    const wb = readWorkbook(
      buildWorkbook({ sheets: [{ name: 'A', sheetId: 1, rows: [[true, { f: 'UPPER("x")', v: 'X' }, { f: 'TRUE()', v: true }, ' padded '], [{ v: null, s: 2 }]] }] }),
    );
    expect(wb.sheets[0]?.rows[0]).toEqual([true, 'X', true, ' padded ']);
    expect(strFromU8(wb.parts['xl/sharedStrings.xml'] as Uint8Array)).toContain('<t xml:space="preserve"> padded </t>');
  });
});
