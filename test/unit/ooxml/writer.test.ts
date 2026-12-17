import { describe, expect, it } from 'vitest';
import { type Action, type Conflict } from '../../../src/engine';
import { validateWorkbook, writeMergedWorkbook } from '../../../src/ooxml';
import { ZipArchive } from '../../../src/ooxml/zip';
import { buildScenarioFiles, scenarioById } from '../../fixtures/generator/index';
import { attr, child, children, packageProblems, parseXml, readWorkbook as readIndependently } from '../fixtures/readback';
import { blockers, merge, part, written } from './mergeHelpers';

function scenario(id: string) {
  const files = buildScenarioFiles(scenarioById(id));
  return merge(files.base, files.current as Uint8Array, files.incoming);
}

const ACTIONS: Action[] = ['incoming', 'current', 'combination-incoming-first', 'combination-current-first'];

describe('round trip: chart, pivot table, macros and styles survive', () => {
  const m = scenario('rich-features');
  const current = buildScenarioFiles(scenarioById('rich-features')).current as Uint8Array;
  const before = ZipArchive.open(current);

  it.each(ACTIONS)('%s', (action) => {
    const out = m.write(m.resolveAll(action));
    const bytes = written(out);
    expect(packageProblems(bytes)).toEqual([]);
    expect(validateWorkbook(bytes, out.ok ? out.expected : [])).toEqual([]);
    const after = ZipArchive.open(bytes);
    // Parts the merge does not touch are copied byte for byte (compressed data included).
    for (const name of [
      'xl/vbaProject.bin',
      'xl/charts/chart1.xml',
      'xl/drawings/drawing1.xml',
      'xl/pivotTables/pivotTable1.xml',
      'xl/pivotCache/pivotCacheRecords1.xml',
      'xl/tables/table1.xml',
      'xl/styles.xml',
      'xl/worksheets/sheet2.xml',
      'xl/worksheets/sheet3.xml',
      'xl/worksheets/sheet4.xml',
    ]) {
      const a = before.entry(name);
      const b = after.entry(name);
      expect(b, name).toBeDefined();
      expect(after.raw(b as never), name).toEqual(before.raw(a as never));
    }
    // calcChain is gone everywhere and Excel recalculates on load.
    expect(after.has('xl/calcChain.xml')).toBe(false);
    expect(part(bytes, '[Content_Types].xml')).not.toContain('calcChain');
    expect(part(bytes, 'xl/_rels/workbook.xml.rels')).not.toContain('calcChain');
    expect(part(bytes, 'xl/workbook.xml')).toContain('fullCalcOnLoad="1"');
    const wb = readIndependently(bytes);
    const orders = wb.sheets.find((s) => s.name === 'Orders');
    // Combination keeps both versions of the edited ORD-1005 row.
    const expectedRows = { incoming: 104, current: 106, 'combination-incoming-first': 110, 'combination-current-first': 110 }[action];
    expect(orders?.rows).toHaveLength(expectedRows);
    expect(wb.sheets.map((s) => s.name)).toEqual(['Orders', 'Customers', 'Summary', 'Pivot']);
    if (action !== 'current') {
      // Rewritten rows keep their number format (cellXfs 2 = #,##0) and formulas are explicit.
      const sheetXml = part(bytes, 'xl/worksheets/sheet1.xml');
      expect(sheetXml).toContain('<c r="D2" s="2"><v>');
      expect(orders?.formulas.get('E3')).toBe('ROUND(D3*0.2,2)');
      expect(sheetXml).not.toContain('t="shared"');
    }
  });

  it('keeps the incoming edit and both appends', () => {
    const wb = readIndependently(written(m.write(m.resolveAll('combination-incoming-first'))));
    const orders = wb.sheets.find((s) => s.name === 'Orders');
    expect(orders?.rows.slice(5, 7).map((r) => [r[0], r[3]])).toEqual([
      ['ORD-1005', 9990],
      ['ORD-1005', 6110],
    ]);
    expect(orders?.rows.slice(102).map((r) => r[0])).toEqual(['ORD-2001', 'ORD-2002', 'ORD-2003', 'ORD-3001', 'ORD-3002', 'ORD-3003', 'ORD-3004', 'ORD-3005']);
    // An appended incoming row keeps its own formula, re-targeted to its new row.
    expect(orders?.formulas.get('E103')).toBe('ROUND(D103*0.2,2)');
    expect(orders?.formulas.get('E7')).toBe('ROUND(D7*0.2,2)');
  });

  it('writes an Open in Excel preview with unresolved conflicts kept as current', () => {
    const out = writeMergedWorkbook(m.sources, m.session, 'preview');
    expect(out.ok).toBe(true);
    const wb = readIndependently(written(out));
    expect(wb.sheets.find((s) => s.name === 'Orders')?.rows).toHaveLength(106);
    expect(() => m.write()).toThrow(expect.objectContaining({ code: 'EMR0300' }) as Error);
  });
});

describe('layout shift: everything that refers to moved rows moves with them', () => {
  const m = scenario('layout-shift');
  // Take incoming's inserted rows, but current's version of everything else.
  const choose = (c: Conflict): Action => (c.scope === 'rows' && c.base.start === c.base.end ? 'incoming' : 'current');
  const bytes = written(m.write(m.resolveAll(choose)));
  const sheet = part(bytes, 'xl/worksheets/sheet1.xml');

  it('re-targets formulas, formats, validation, merged cells and hyperlinks', () => {
    const wb = readIndependently(bytes);
    const tasks = wb.sheets[0];
    expect(tasks?.rows.map((r) => r[0]).slice(5, 10)).toEqual(['Task 05', 'Task 05a', 'Task 05b', 'Task 05c', 'Task 06']);
    expect(tasks?.formulas.get('C25')).toBe('SUM(C2:C24)');
    expect(sheet).toContain('<conditionalFormatting sqref="C2:C24">');
    expect(sheet).toContain('sqref="B2:B24"');
    expect(sheet).toContain('<mergeCell ref="A26:C26"/>');
    expect(sheet).toContain('<hyperlink ref="A13"');
    expect(sheet).toContain('<dimension ref="A1:C26"/>');
    expect(part(bytes, 'xl/workbook.xml')).toContain('<definedName name="TaskHours">Tasks!$C$2:$C$24</definedName>');
    expect(packageProblems(bytes)).toEqual([]);
  });

  it('moves the note, its shape, the chart anchor and the chart series', () => {
    expect(part(bytes, 'xl/comments1.xml')).toContain('ref="B18"');
    const vml = part(bytes, 'xl/drawings/vmlDrawing1.vml');
    expect(vml).toContain('<x:Row>17</x:Row>');
    expect(vml).toContain('<x:Anchor>2, 15, 17, 2, 4, 15, 21, 4</x:Anchor>');
    const drawing = parseXml(part(bytes, 'xl/drawings/drawing1.xml'));
    const anchor = child(child(drawing, 'xdr:wsDr'), 'xdr:twoCellAnchor');
    const row = (marker: string): string => String((child(child(anchor, marker), 'xdr:row')['#text'] as string[] | string | undefined) ?? '');
    expect([row('xdr:from'), row('xdr:to')]).toEqual(['0', '18']);
    const chart = part(bytes, 'xl/charts/chart1.xml');
    expect(chart).toContain('<c:f>Tasks!$A$2:$A$24</c:f>');
    expect(chart).toContain('<c:f>Tasks!$C$2:$C$24</c:f>');
    expect(chart).toContain('<c:f>Tasks!$C$1</c:f>');
  });

  it('imports the incoming-only style into the current style sheet', () => {
    const styles = parseXml(part(bytes, 'xl/styles.xml'));
    const sheetDoc = child(styles, 'styleSheet');
    const xfs = children(child(sheetDoc, 'cellXfs'), 'xf');
    const s = Number(/<c r="C7" s="(\d+)"/.exec(sheet)?.[1]);
    const xf = xfs[s];
    expect(s).toBe(6);
    const numFmt = children(child(sheetDoc, 'numFmts'), 'numFmt').find((n) => attr(n, 'numFmtId') === attr(xf ?? {}, 'numFmtId'));
    expect(attr(numFmt ?? {}, 'formatCode')).toBe('0.0%');
    const fill = children(child(sheetDoc, 'fills'), 'fill')[Number(attr(xf ?? {}, 'fillId'))];
    expect(JSON.stringify(fill)).toContain('FFFFFF00');
    const font = children(child(sheetDoc, 'fonts'), 'font')[Number(attr(xf ?? {}, 'fontId'))];
    expect(JSON.stringify(font)).toContain('FFC00000');
    // Cells from current keep their indexes.
    expect(sheet).toMatch(/<c r="C2"( s="0")?><v>/);
  });

  it('changes nothing when current is accepted everywhere', () => {
    const out = written(m.write(m.resolveAll('current')));
    const original = ZipArchive.open(buildScenarioFiles(scenarioById('layout-shift')).current as Uint8Array);
    const after = ZipArchive.open(out);
    for (const entry of original.entries) {
      if (entry.name !== 'xl/workbook.xml' && entry.name !== '[Content_Types].xml' && entry.name !== 'xl/_rels/workbook.xml.rels') {
        expect(after.raw(after.entry(entry.name) as never), entry.name).toEqual(original.raw(entry));
      }
    }
  });
});

describe('sheets added, renamed and deleted', () => {
  const m = scenario('renamed-sheet');

  it('copies sheets only incoming has, with their names and cells', () => {
    const bytes = written(m.write(m.resolveAll('combination-current-first')));
    const wb = readIndependently(bytes);
    expect(wb.sheets.map((s) => [s.name, s.sheetId])).toEqual([
      ['Q3 Final', 1],
      ['Comments', 2],
      ['Archive', 3],
      ['Q4', 4],
    ]);
    expect(wb.sheets[2]?.rows).toEqual([
      ['Year', 'Revenue'],
      ['2024', 51000],
      ['2025', 57000],
    ]);
    expect(packageProblems(bytes)).toEqual([]);
  });

  it('removes a sheet with all of its parts', () => {
    const base = { sheets: [{ name: 'Keep', sheetId: 1, rows: [['A'], [1]] }, { name: 'Drop', sheetId: 2, rows: [['B'], [2]], table: { name: 'DropTable', ref: 'A1:A2' } }] };
    const current = { sheets: [base.sheets[0] as never] };
    const r = merge(base, base, current);
    const bytes = written(r.write(r.resolveAll('incoming')));
    expect(Object.keys(ZipArchive.open(bytes).entries.map((e) => e.name))).not.toContain('xl/tables/table1.xml');
    expect(ZipArchive.open(bytes).has('xl/tables/table1.xml')).toBe(false);
    expect(ZipArchive.open(bytes).has('xl/worksheets/sheet2.xml')).toBe(false);
    expect(readIndependently(bytes).sheets.map((s) => s.name)).toEqual(['Keep']);
    expect(packageProblems(bytes)).toEqual([]);
  });

  it('renames sheet references in formulas, names and charts', () => {
    const data = (name: string) => ({ name, sheetId: 1, rows: [['V'], [1], [2]] });
    const calc = (ref: string) => ({ name: 'Calc', sheetId: 2, rows: [['T'], [{ f: `SUM(${ref}!A2:A3)`, v: 3 }], ['note']] });
    const base = { sheets: [data('Data'), calc('Data')], definedNames: [{ name: 'Vals', ref: 'Data!$A$2:$A$3' }] };
    const current = { ...base, sheets: [data('Data'), { ...calc('Data'), rows: [['T'], [{ f: 'SUM(Data!A2:A3)', v: 3 }], ['edited']] }] };
    // As Excel does, renaming the sheet in incoming also renames it in formulas and names.
    const incoming = { sheets: [data('Raw Data'), calc("'Raw Data'")], definedNames: [{ name: 'Vals', ref: "'Raw Data'!$A$2:$A$3" }] };
    const r = merge(base, current, incoming);
    const bytes = written(r.write(r.resolveAll((c) => (c.scope === 'sheet' ? 'incoming' : 'current'))));
    const calcSheet = readIndependently(bytes).sheets[1];
    expect(calcSheet?.formulas.get('A2')).toBe("SUM('Raw Data'!A2:A3)");
    expect(calcSheet?.rows[2]).toEqual(['edited']);
    expect(part(bytes, 'xl/workbook.xml')).toContain("<definedName name=\"Vals\">'Raw Data'!$A$2:$A$3</definedName>");
  });
});

describe('blockers', () => {
  it('passes engine blockers and unresolved conflicts through', () => {
    const base = { sheets: [{ name: 'S', sheetId: 1, rows: [['ID', 'Name', 'Note'], [1, 'a', 'x']] }] };
    const moved = { sheets: [{ name: 'S', sheetId: 1, rows: [['Note', 'ID', 'Name', 'Extra'], ['x', 1, 'a', 0]] }] };
    const r = merge(base, moved, base);
    expect(blockers(r.write(r.resolveAll('current')))).toContain('column-moved');
    // Column conflicts produce no placeholder rows, but still count as unresolved.
    expect(() => r.write()).toThrow(expect.objectContaining({ code: 'EMR0300' }) as Error);
    const preview = writeMergedWorkbook(r.sources, r.session, 'preview');
    expect(preview.ok && preview.warnings.map((w) => w.code)).toContain('column-moved');
  });

  it('refuses whole-file results', () => {
    const files = buildScenarioFiles(scenarioById('modify-delete'));
    const r = merge(files.base, files.current as Uint8Array, undefined);
    expect(() => r.write(r.resolveAll('current'))).toThrow(/whole file/);
  });
});
