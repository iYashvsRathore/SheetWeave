import { describe, expect, it } from 'vitest';
import type { Conflict } from '../../../src/engine';
import { writeMergedWorkbook } from '../../../src/ooxml';
import { buildWorkbook, type SheetSpec, type WorkbookSpec } from '../../fixtures/generator/workbook';
import { blockers, merge, part, patchZip, written } from './mergeHelpers';

/** Less common writer paths: markup that is removed, moved or blocked when rows change. */

const NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const sheet = (rows: SheetSpec['rows'], extra: Partial<SheetSpec> = {}, name = 'S', sheetId = 1): SheetSpec => ({ name, sheetId, rows, ...extra });
const book = (...sheets: SheetSpec[]): WorkbookSpec => ({ sheets });
const isInsertion = (c: Conflict): boolean => c.scope === 'rows' && c.base.start === c.base.end;
/** Writes in preview mode: blockers become warnings, so writer paths can be checked on any input. */
const preview = (r: ReturnType<typeof merge>, session: ReturnType<ReturnType<typeof merge>['resolveAll']>): Uint8Array => written(writeMergedWorkbook(r.sources, session, 'preview'));
const five = (): SheetSpec['rows'] => [['H'], ['a'], ['b'], ['c'], ['d'], ['e']];
const withMarkup = (spec: WorkbookSpec, markup: string, before = '<pageMargins'): Uint8Array => patchZip(buildWorkbook(spec), { 'xl/worksheets/sheet1.xml': (old) => old.replace(before, `${markup}${before}`) });

describe('markup on deleted rows', () => {
  const markup =
    '<mergeCells count="1"><mergeCell ref="A5:A6"/></mergeCells><conditionalFormatting sqref="A5:A6"><cfRule type="expression" dxfId="0" priority="1"><formula>A5="x"</formula></cfRule></conditionalFormatting>' +
    '<dataValidations count="1"><dataValidation type="list" sqref="A5:A6"><formula1>"a,b"</formula1></dataValidation></dataValidations>';
  const views = '<sheetViews><sheetView workbookViewId="0"><selection activeCell="A6" sqref="A5:A6"/></sheetView></sheetViews>';
  const make = (rows: SheetSpec['rows'], withExtras: boolean): Uint8Array => {
    const bytes = withMarkup(book(sheet(rows)), withExtras ? markup : '');
    return patchZip(bytes, { 'xl/worksheets/sheet1.xml': (old) => old.replace(/<sheetViews>.*<\/sheetViews>/, views).replace('<pageMargins', '<sortState ref="A5:A6"><sortCondition ref="A5:A6"/></sortState><protectedRanges><protectedRange sqref="A5:A6" name="p"/></protectedRanges><colBreaks count="1"><brk id="0" man="1"/></colBreaks><pageMargins') });
  };

  it('removes merged cells, formats, validation, filters and protection whose rows are all gone', () => {
    const r = merge(make(five(), true), make(five(), true), make([['H'], ['a'], ['b'], ['c']], false));
    const preview = writeMergedWorkbook(r.sources, r.resolveAll('incoming'), 'preview');
    const xml = part(written(preview), 'xl/worksheets/sheet1.xml');
    expect(xml).not.toContain('mergeCell');
    expect(xml).not.toContain('conditionalFormatting');
    expect(xml).not.toContain('dataValidation');
    expect(xml).not.toContain('sortState');
    expect(xml).not.toContain('protectedRange ');
    expect(xml).toContain('<selection sqref="A1"/>');
    expect(xml).toContain('<colBreaks count="1"><brk id="0" man="1"/></colBreaks>');
  });
});

describe('tables, drawings and notes on sheets whose rows move', () => {
  it('moves a table with its filter, and leaves absolute drawings in place', () => {
    const spec = (rows: SheetSpec['rows']): Uint8Array =>
      patchZip(buildWorkbook(book(sheet(rows, { table: { name: 'T', ref: `A3:A${rows.length}` }, chart: { title: 'c', from: { row: 1, col: 3 }, to: { row: 4, col: 6 }, firstRow: 3, lastRow: rows.length - 1, categoryCol: 0, valueCol: 0, seriesNameRow: 2 } }))), {
        'xl/tables/table1.xml': (old) => old.replace(/<autoFilter ref="([^"]+)"\/>/, '<autoFilter ref="$1"><filterColumn colId="0"><filters><filter val="a"/></filters></filterColumn></autoFilter>'),
        'xl/drawings/drawing1.xml': (old) => old.replace('<xdr:twoCellAnchor>', '<xdr:twoCellAnchor editAs="absolute">'),
      });
    const rows = [['x'], ['y'], ['Name'], ['a'], ['b']];
    const r = merge(spec(rows), spec(rows), spec([['x'], ['new'], ['y'], ['Name'], ['a'], ['b']]));
    const bytes = preview(r, r.resolveAll((c) => (isInsertion(c) ? 'incoming' : 'current')));
    expect(part(bytes, 'xl/tables/table1.xml')).toContain('ref="A4:A6"');
    expect(part(bytes, 'xl/tables/table1.xml')).toContain('<autoFilter ref="A4:A6"><filterColumn colId="0">');
    expect(part(bytes, 'xl/drawings/drawing1.xml')).toContain('<xdr:row>1</xdr:row>');
  });

  it('moves one-cell anchors and leaves malformed note anchors alone', () => {
    const spec = (rows: SheetSpec['rows'], noteRow: number): Uint8Array =>
      patchZip(buildWorkbook(book(sheet(rows, { notes: [{ ref: `A${noteRow}`, author: 'a', text: 'n' }], chart: { title: 'c', from: { row: 3, col: 3 }, to: { row: 6, col: 6 }, firstRow: 1, lastRow: 2, categoryCol: 0, valueCol: 0, seriesNameRow: 0 } }))), {
        'xl/drawings/drawing1.xml': (old) => old.replace('<xdr:twoCellAnchor>', '<xdr:oneCellAnchor>').replace('</xdr:twoCellAnchor>', '</xdr:oneCellAnchor>').replace(/<xdr:to>.*<\/xdr:to>/, '<xdr:ext cx="1" cy="1"/>'),
        'xl/drawings/vmlDrawing1.vml': (old) => old.replace(/<x:Anchor>[^<]*<\/x:Anchor>/, '<x:Anchor>bad</x:Anchor>'),
      });
    const r = merge(spec(five(), 4), spec(five(), 4), spec([['H'], ['new'], ['a'], ['b'], ['c'], ['d'], ['e']], 5));
    const bytes = preview(r, r.resolveAll('incoming'));
    expect(part(bytes, 'xl/drawings/drawing1.xml')).toContain('<xdr:from><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row>');
    expect(part(bytes, 'xl/comments1.xml')).toContain('ref="A5"');
    const vml = part(bytes, 'xl/drawings/vmlDrawing1.vml');
    expect(vml).toContain('<x:Row>4</x:Row>');
    expect(vml).toContain('<x:Anchor>bad</x:Anchor>');
  });
});

describe('pivot caches, charts and names that refer to changed sheets', () => {
  const data = (name: string, rows: SheetSpec['rows']): SheetSpec => sheet(rows, {}, name, 1);
  const pivot = (source: string): SheetSpec => sheet([['T']], { pivot: { name: 'P', sourceSheet: source, sourceLastRow: 2, sourceLastCol: 1, rowField: 0, dataField: 1, at: { row: 2, col: 0 } } }, 'Pivot', 2);
  const rows: SheetSpec['rows'] = [['Region', 'Amount'], ['North', 1], ['South', 2]];

  it('renames the pivot source sheet and moves its range', () => {
    const base = book(data('Data', rows), pivot('Data'));
    const incoming = book(data('Raw', [['Region', 'Amount'], ['East', 5], ['North', 1], ['South', 2]]), pivot('Raw'));
    const r = merge(base, base, incoming);
    const bytes = preview(r, r.resolveAll((c) => (c.scope === 'sheet' || isInsertion(c) ? 'incoming' : 'current')));
    const definition = part(bytes, 'xl/pivotCache/pivotCacheDefinition1.xml');
    expect(definition).toContain('sheet="Raw"');
    expect(definition).toContain('ref="A1:B4"');
    expect(definition).toContain('refreshOnLoad="1"');
  });

  it('blocks when a chart refers to a sheet the merge removes', () => {
    const chart = (extra: SheetSpec[]): Uint8Array =>
      patchZip(buildWorkbook({ sheets: [sheet([['k', 'v'], ['a', 1]], { chart: { title: 'c', from: { row: 1, col: 3 }, to: { row: 4, col: 6 }, firstRow: 1, lastRow: 1, categoryCol: 0, valueCol: 1, seriesNameRow: 0 } }, 'Chart', 1), ...extra] }), {
        'xl/charts/chart1.xml': (old) => old.replace(/<c:val><c:numRef><c:f>[^<]*<\/c:f>/, '<c:val><c:numRef><c:f>Data!$B$2:$B$3</c:f>'),
      });
    const base = chart([{ ...data('Data', rows), sheetId: 2 }]);
    const r = merge(base, base, chart([]));
    expect(blockers(r.write(r.resolveAll('incoming')))).toEqual(expect.arrayContaining(['sheet-removed']));
  });
  it('drops names local to a removed sheet and re-indexes the others', () => {
    const spec = (sheets: SheetSpec[], names: NonNullable<WorkbookSpec['definedNames']>): WorkbookSpec => ({ sheets, definedNames: names });
    const a = sheet([['a']], {}, 'A', 1);
    const b = sheet([['b'], [1]], {}, 'B', 2);
    const base = spec([a, b], [{ name: 'OnA', ref: 'A!$A$1', localSheetId: 0 }, { name: 'OnB', ref: 'B!$A$2', localSheetId: 1 }]);
    const r = merge(base, base, spec([b], [{ name: 'OnB', ref: 'B!$A$2', localSheetId: 0 }]));
    const workbook = part(written(r.write(r.resolveAll('incoming'))), 'xl/workbook.xml');
    expect(workbook).toContain('<definedName name="OnB" localSheetId="0">B!$A$2</definedName>');
    expect(workbook).not.toContain('OnA');
    const onlyLocal = merge(spec([a, b], [{ name: 'OnA', ref: 'A!$A$1', localSheetId: 0 }]), spec([a, b], [{ name: 'OnA', ref: 'A!$A$1', localSheetId: 0 }]), book(b));
    expect(part(written(onlyLocal.write(onlyLocal.resolveAll('incoming'))), 'xl/workbook.xml')).not.toContain('definedNames');
  });
});

describe('sheet lists, styles and key columns', () => {
  it('keeps a chart sheet that comes first', () => {
    const add = (bytes: Uint8Array): Uint8Array =>
      patchZip(bytes, {
        'xl/chartsheets/sheet1.xml': '<chartsheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>',
        'xl/workbook.xml': (old) => old.replace('<sheets>', '<sheets><sheet name="Graph" sheetId="9" r:id="rId90"/>'),
        'xl/_rels/workbook.xml.rels': (old) => old.replace('</Relationships>', '<Relationship Id="rId90" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartsheet" Target="chartsheets/sheet1.xml"/></Relationships>'),
        '[Content_Types].xml': (old) => old.replace('</Types>', '<Override PartName="/xl/chartsheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml"/></Types>'),
      });
    const base = add(buildWorkbook(book(sheet([['a'], [1]]))));
    const r = merge(base, base, add(buildWorkbook(book(sheet([['a'], [2]])))));
    expect(part(written(r.write(r.resolveAll('incoming'))), 'xl/workbook.xml')).toMatch(/<sheets><sheet name="Graph"[^>]*\/><sheet name="S"/);
  });

  it('creates a style sheet when current has none', () => {
    const noStyles = (bytes: Uint8Array): Uint8Array =>
      patchZip(bytes, {
        'xl/styles.xml': null,
        'xl/_rels/workbook.xml.rels': (old) => old.replace(/<Relationship[^>]*styles[^>]*\/>/, ''),
        '[Content_Types].xml': (old) => old.replace(/<Override[^>]*styles[^>]*\/>/, ''),
        'xl/worksheets/sheet1.xml': (old) => old.replace(/ s="\d+"/g, ''),
      });
    const base = noStyles(buildWorkbook(book(sheet([['a'], [1]], { styleHeader: false }))));
    const incoming = buildWorkbook(book(sheet([['a'], [1], [{ v: 2, s: 2 }]], { styleHeader: false })));
    const r = merge(base, base, incoming);
    const bytes = preview(r, r.resolveAll('incoming'));
    expect(part(bytes, 'xl/styles.xml')).toContain('numFmtId="3"');
    expect(part(bytes, 'xl/_rels/workbook.xml.rels')).toContain('styles.xml');
  });

  it('passes key-column blockers through with their header', () => {
    const r = merge(book(sheet([['ID'], [1]])), book(sheet([['ID'], [1]])), book(sheet([['ID'], [2]])), { keyColumns: { S: 'Missing' } });
    const out = r.write(r.resolveAll('current'));
    expect(out.ok ? [] : out.blockers).toEqual([{ code: 'key-column-missing', sheet: 'S', name: 'Missing' }]);
  });

  it('writes empty rows that only carry formatting, and an empty sheet', () => {
    const base = patchZip(buildWorkbook(book(sheet([['a'], [1]]))), { 'xl/worksheets/sheet1.xml': (old) => old.replace('</sheetData>', '<row r="5" ht="40" customHeight="1"/></sheetData>') });
    const incoming = patchZip(buildWorkbook(book(sheet([['a'], [2]]))), { 'xl/worksheets/sheet1.xml': (old) => old.replace('</sheetData>', '<row r="5" ht="40" customHeight="1"/></sheetData>') });
    const r = merge(base, base, incoming);
    expect(part(written(r.write(r.resolveAll('incoming'))), 'xl/worksheets/sheet1.xml')).toContain('<row r="5" ht="40" customHeight="1"/>');
    const emptied = merge(book(sheet([['a']])), book(sheet([['a']])), patchZip(buildWorkbook(book(sheet([['a']]))), { 'xl/worksheets/sheet1.xml': `<worksheet ${NS}><sheetData/></worksheet>` }));
    const xml = part(preview(emptied, emptied.resolveAll('incoming')), 'xl/worksheets/sheet1.xml');
    expect(xml).toContain('<sheetData/>');
    expect(xml).toContain('<dimension ref="A1"/>');
  });
});
