import { unzipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import type { Conflict } from '../../../src/engine';
import { validateWorkbook } from '../../../src/ooxml';
import { buildWorkbook, type SheetSpec, type WorkbookSpec } from '../../fixtures/generator/workbook';
import { blockers, MAIN_NS, merge, part, patchZip, written } from './mergeHelpers';

const sheet = (rows: SheetSpec['rows'], extra: Partial<SheetSpec> = {}, name = 'S', sheetId = 1): SheetSpec => ({ name, sheetId, rows, ...extra });
const book = (...sheets: SheetSpec[]): WorkbookSpec => ({ sheets });
const rowsXml = (cells: string): Uint8Array =>
  patchZip(buildWorkbook(book(sheet([['A']]))), { 'xl/worksheets/sheet1.xml': `<worksheet ${MAIN_NS}><sheetData>${cells}</sheetData><pageMargins left="1" right="1" top="1" bottom="1" header="0" footer="0"/></worksheet>` });
const isInsertion = (c: Conflict): boolean => c.scope === 'rows' && c.base.start === c.base.end;

describe('write blockers', () => {
  it('reference-removed: a formula from incoming refers to a row the merge deletes', () => {
    const base = book(sheet([['V'], [1], [2], [3], [{ f: 'A2+1', v: 2 }]]));
    const current = book(sheet([['V'], [1], [3], [{ f: 'A2+1', v: 2 }]]));
    const incoming = book(sheet([['V'], [1], [2], [3], [{ f: 'A3*10', v: 20 }]]));
    const r = merge(base, current, incoming);
    const out = r.write(r.resolveAll((c) => (c.kind === 'current-only' ? 'current' : 'incoming')));
    expect(out.ok ? [] : out.blockers).toEqual([{ code: 'reference-removed', sheet: 'S', cell: 'A4' }]);
  });

  it('sheet-removed: a formula from incoming refers to a sheet the merge deletes', () => {
    const base = book(sheet([['A'], [1]]), sheet([['B'], [2]], {}, 'T', 2));
    const r = merge(base, book(sheet([['A'], [1]])), book(sheet([['A'], [{ f: 'T!A2', v: 2 }]]), sheet([['B'], [2]], {}, 'T', 2)));
    expect(blockers(r.write(r.resolveAll((c) => (c.scope === 'sheet' ? 'current' : 'incoming'))))).toEqual(['sheet-removed']);
  });

  it.each([
    ['[1]Other!A1', 'unsupported-reference'],
    ['SUM(S:T!A1)', 'unsupported-reference'],
    ['Rate*2', 'missing-name'],
    ['SUM(Sales[Amount])', 'missing-name'],
  ])('%s from incoming: %s', (formula, code) => {
    const base = book(sheet([['A'], [1]]), sheet([['B'], [2]], {}, 'T', 2));
    const incoming = book(sheet([['A'], [{ f: formula, v: 1 }]]), sheet([['B'], [2]], {}, 'T', 2));
    const r = merge(base, base, incoming);
    expect(blockers(r.write(r.resolveAll('incoming')))).toEqual([code]);
    // The same formula already in current is kept as written: current's names and links are its own.
    const kept = merge(base, incoming, base);
    expect(blockers(kept.write(kept.resolveAll('current')))).toEqual([]);
  });

  it('array-formula-split: an array formula would mix rows from two versions', () => {
    const array = (b3: number): Uint8Array =>
      rowsXml(`<row r="1"><c r="A1" t="inlineStr"><is><t>A</t></is></c></row><row r="2"><c r="A2"><f t="array" ref="A2:A3">B2:B3*2</f><v>2</v></c><c r="B2"><v>1</v></c></row><row r="3"><c r="A3"><v>4</v></c><c r="B3"><v>${b3}</v></c></row>`);
    const r = merge(array(2), array(2), array(5));
    expect(blockers(r.write(r.resolveAll('incoming')))).toEqual(['array-formula-split']);
    expect(blockers(r.write(r.resolveAll('current')))).toEqual([]);
  });

  it('merged-cells-split: rows inserted inside merged cells', () => {
    const rows = [['H'], ['a'], ['b'], ['c']];
    const r = merge(book(sheet(rows, { mergeCells: ['A2:A4'] })), book(sheet(rows, { mergeCells: ['A2:A4'] })), book(sheet([['H'], ['a'], ['new'], ['b'], ['c']], { mergeCells: ['A2:A5'] })));
    expect(blockers(r.write(r.resolveAll('incoming')))).toEqual(['merged-cells-split']);
  });

  it('pivot-area-changed: a row from incoming would overwrite pivot table output', () => {
    const data = sheet([['Region', 'Amount'], ['North', 1], ['South', 2]], {}, 'Data', 1);
    const pivot = (rows: SheetSpec['rows']): SheetSpec => sheet(rows, { pivot: { name: 'P', sourceSheet: 'Data', sourceLastRow: 2, sourceLastCol: 1, rowField: 0, dataField: 1, at: { row: 2, col: 0 } } }, 'Pivot', 2);
    const base = book(data, pivot([['Title']]));
    const r = merge(base, base, book(data, pivot([['Title'], [], [], [], [null, null, null, 'note']])));
    expect(blockers(r.write(r.resolveAll('incoming')))).toEqual(['pivot-area-changed']);
    expect(blockers(r.write(r.resolveAll('current')))).toEqual([]);
  });

  it('note-removed and hyperlink-removed: the merge deletes an annotated row', () => {
    const extras = { notes: [{ ref: 'A3', author: 'Ira', text: 'n' }], hyperlinks: [{ ref: 'A3', target: 'https://example.com/' }] };
    const base = book(sheet([['H'], ['a'], ['b'], ['c']], extras));
    const r = merge(base, base, book(sheet([['H'], ['a'], ['c']])));
    const codes = blockers(r.write(r.resolveAll('incoming')));
    expect(codes).toEqual(expect.arrayContaining(['note-removed', 'hyperlink-removed']));
  });

  it('threaded-comments-moved: rows move on a sheet with threaded comments', () => {
    const base = buildWorkbook(book(sheet([['H'], ['a'], ['b']], { notes: [{ ref: 'A2', author: 'Ira', text: 'n' }] })));
    const current = patchZip(base, {
      'xl/threadedComments/threadedComment1.xml': '<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"><threadedComment ref="A2" id="{00000000-0000-0000-0000-000000000001}"><text>n</text></threadedComment></ThreadedComments>',
      'xl/worksheets/_rels/sheet1.xml.rels': (old) => old.replace('</Relationships>', '<Relationship Id="rId9" Type="http://schemas.microsoft.com/office/2017/10/relationships/threadedComment" Target="../threadedComments/threadedComment1.xml"/></Relationships>'),
      '[Content_Types].xml': (old) => old.replace('</Types>', '<Override PartName="/xl/threadedComments/threadedComment1.xml" ContentType="application/vnd.ms-excel.threadedcomments+xml"/></Types>'),
    });
    const incoming = buildWorkbook(book(sheet([['H'], ['new'], ['a'], ['b']], { notes: [{ ref: 'A3', author: 'Ira', text: 'n' }] })));
    const r = merge(base, current, incoming);
    expect(blockers(r.write(r.resolveAll('incoming')))).toEqual(['threaded-comments-moved']);
  });

  it('table-changed: the header row of a table would come from incoming', () => {
    const table = (header: string): SheetSpec => sheet([['Name', header], ['a', 1]], { table: { name: 'T1', ref: 'A1:B2' } });
    const r = merge(book(table('Qty')), book(table('Qty')), book(table('Quantity')));
    expect(blockers(r.write(r.resolveAll('incoming')))).toEqual(expect.arrayContaining(['table-changed']));
  });

  it('table-name-conflict: a sheet copied from incoming has a table name current already uses', () => {
    const a = (withTable: boolean): SheetSpec => sheet([['Name'], ['a']], withTable ? { table: { name: 'T1', ref: 'A1:A2' } } : {}, 'A', 1);
    const b = sheet([['Other'], ['x']], { table: { name: 'T1', ref: 'A1:A2' } }, 'B', 2);
    const r = merge(book(a(false)), book(a(true)), book(a(false), b));
    expect(blockers(r.write(r.resolveAll('incoming')))).toEqual(['table-name-conflict']);
  });

  it('unsupported-part: a sheet copied from incoming has a pivot table', () => {
    const data = sheet([['Region', 'Amount'], ['North', 1]], {}, 'Data', 1);
    const pivot = sheet([['T']], { pivot: { name: 'P', sourceSheet: 'Data', sourceLastRow: 1, sourceLastCol: 1, rowField: 0, dataField: 1, at: { row: 2, col: 0 } } }, 'Pivot', 2);
    const r = merge(book(data), book(data), book(data, pivot));
    expect(blockers(r.write(r.resolveAll('incoming')))).toEqual(expect.arrayContaining(['unsupported-part']));
    const removed = merge(book(data, pivot), book(data, pivot), book(data));
    expect(blockers(removed.write(removed.resolveAll('incoming')))).toEqual(expect.arrayContaining(['unsupported-part']));
  });

  it('unsupported-cell-metadata: dynamic-array metadata copied from incoming', () => {
    const cell = (meta: string, n: number): Uint8Array => rowsXml(`<row r="1"><c r="A1"${meta}><f>SEQUENCE(${n})</f><v>1</v></c></row>`);
    const r = merge(cell('', 1), cell('', 1), cell(' cm="1"', 2));
    expect(blockers(r.write(r.resolveAll('incoming')))).toEqual(['unsupported-cell-metadata']);
    expect(blockers(r.write(r.resolveAll('current')))).toEqual([]);
  });

  it('passes duplicate sheet names from the result through', () => {
    const base = book(sheet([['A']], {}, 'One', 1), sheet([['B']], {}, 'Two', 2));
    const r = merge(base, book(sheet([['A']], {}, 'X', 1), sheet([['B']], {}, 'Two', 2)), book(sheet([['A']], {}, 'One', 1), sheet([['B']], {}, 'X', 2)));
    expect(blockers(r.write(r.resolveAll((c) => (c.sheetKey === 'b1' ? 'current' : 'incoming'))))).toEqual(['duplicate-sheet-name']);
  });

  it('moves a pivot table down when incoming inserts rows above it', () => {
    const data = sheet([['Region', 'Amount'], ['North', 1], ['South', 2]], {}, 'Data', 1);
    const pivot = (rows: SheetSpec['rows']): SheetSpec => sheet(rows, { pivot: { name: 'P', sourceSheet: 'Data', sourceLastRow: 2, sourceLastCol: 1, rowField: 0, dataField: 1, at: { row: 2, col: 0 } } }, 'Pivot', 2);
    const base = book(data, pivot([['Title']]));
    const r = merge(base, base, book(data, pivot([['New first row'], ['Title']])));
    const bytes = written(r.write(r.resolveAll((c) => (isInsertion(c) ? 'incoming' : 'current'))));
    expect(part(bytes, 'xl/pivotTables/pivotTable1.xml')).toContain('<location ref="A4:B7"');
    expect(part(bytes, 'xl/pivotCache/pivotCacheDefinition1.xml')).toContain('refreshOnLoad="1"');
  });
});

describe('incoming changes outside the cell data', () => {
  const base = (): WorkbookSpec =>
    book(
      sheet([['Name', 'Qty'], ['a', 1], ['b', 2], ['c', 3]], { columnWidths: [10, 8], table: { name: 'Items', ref: 'A1:B4' }, chart: { title: 'Qty', from: { row: 1, col: 4 }, to: { row: 10, col: 9 }, firstRow: 1, lastRow: 3, categoryCol: 0, valueCol: 1, seriesNameRow: 0 } }),
      sheet([['X'], [1], [2]], {}, 'T', 2),
    );
  const withSheet = (change: Partial<SheetSpec>): WorkbookSpec => {
    const b = base();
    return { ...b, sheets: [{ ...(b.sheets[0] as SheetSpec), ...change }, b.sheets[1] as SheetSpec] };
  };
  const patched = (changes: Parameters<typeof patchZip>[1]): Uint8Array => patchZip(buildWorkbook(base()), changes);

  const cases: [string, () => Uint8Array | WorkbookSpec][] = [
    ['vba', () => patchZip(buildWorkbook(base()), { 'xl/vbaProject.bin': Uint8Array.of(1, 2, 3), 'xl/_rels/workbook.xml.rels': (old) => old.replace('</Relationships>', '<Relationship Id="rId99" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>'), '[Content_Types].xml': (old) => old.replace('</Types>', '<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>') })],
    ['defined-names', () => ({ ...base(), definedNames: [{ name: 'Qtys', ref: 'S!$B$2:$B$4' }] })],
    ['column-format', () => withSheet({ columnWidths: [10, 20] })],
    ['conditional-formatting', () => withSheet({ conditionalFormatting: [{ sqref: 'B2:B4', greaterThan: 1 }] })],
    ['data-validation', () => withSheet({ listValidations: [{ sqref: 'A2:A4', values: ['a', 'b'] }] })],
    ['notes', () => withSheet({ notes: [{ ref: 'A2', author: 'Ira', text: 'n' }] })],
    ['hyperlinks', () => withSheet({ hyperlinks: [{ ref: 'A2', target: 'https://example.com/' }] })],
    ['merged-cells', () => withSheet({ mergeCells: ['A5:B5'] })],
    ['autofilter', () => withSheet({ autoFilter: 'A1:B4' })],
    ['sheet-view', () => withSheet({ freezeHeader: true })],
    ['chart', () => withSheet({ chart: { title: 'Quantity', from: { row: 1, col: 4 }, to: { row: 10, col: 9 }, firstRow: 1, lastRow: 3, categoryCol: 0, valueCol: 1, seriesNameRow: 0 } })],
    ['drawing', () => withSheet({ chart: { title: 'Qty', from: { row: 2, col: 4 }, to: { row: 10, col: 9 }, firstRow: 1, lastRow: 3, categoryCol: 0, valueCol: 1, seriesNameRow: 0 } })],
    ['table', () => patched({ 'xl/tables/table1.xml': (old) => old.replace('TableStyleMedium2', 'TableStyleLight1') })],
    ['style-definitions', () => patched({ 'xl/styles.xml': (old) => old.replace('<sz val="11"/>', '<sz val="12"/>') })],
    ['workbook-settings', () => patched({ 'xl/workbook.xml': (old) => old.replace('<workbookPr ', '<workbookPr date1904="1" ') })],
    ['workbook-part', () => patched({ 'docProps/custom.xml': '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties"/>', '_rels/.rels': (old) => old.replace('</Relationships>', '<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties" Target="docProps/custom.xml"/></Relationships>'), '[Content_Types].xml': (old) => old.replace('</Types>', '<Override PartName="/docProps/custom.xml" ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/></Types>') })],
    ['sheet-visibility', () => patched({ 'xl/workbook.xml': (old) => old.replace('name="T" sheetId="2"', 'name="T" sheetId="2" state="hidden"') })],
    ['sheet-order', () => ({ sheets: [base().sheets[1] as SheetSpec, base().sheets[0] as SheetSpec] })],
    ['sheet-settings', () => patched({ 'xl/worksheets/sheet1.xml': (old) => old.replace('<pageMargins', '<sheetProtection sheet="1"/><pageMargins') })],
    ['row-format', () => patched({ 'xl/worksheets/sheet1.xml': (old) => old.replace('<row r="3">', '<row r="3" ht="30" customHeight="1">') })],
  ];

  it.each(cases)('%s', (change, build) => {
    const incoming = build();
    const r = merge(base(), base(), incoming);
    expect(blockers(r.write(r.resolveAll('current')))).toEqual([`incoming-change:${change}`]);
    // Nothing is lost when current made the same change.
    const same = merge(base(), incoming, incoming);
    expect(blockers(same.write(same.resolveAll('current')))).toEqual([]);
  });

  it('is not reported for incoming row formats on rows the result takes from incoming', () => {
    const incoming = patchZip(buildWorkbook(withSheet({ rows: [['Name', 'Qty'], ['a', 1], ['b', 20], ['c', 3]] })), { 'xl/worksheets/sheet1.xml': (old) => old.replace('<row r="3">', '<row r="3" ht="30" customHeight="1">') });
    const r = merge(base(), base(), incoming);
    expect(blockers(r.write(r.resolveAll('incoming')))).toEqual([]);
    expect(blockers(r.write(r.resolveAll('current')))).toEqual(['incoming-change:row-format']);
  });

  it('compares incoming with current when there is no base', () => {
    const r = merge(undefined, base(), withSheet({ conditionalFormatting: [{ sqref: 'B2:B4', greaterThan: 1 }] }));
    expect(blockers(r.write(r.resolveAll('current')))).toEqual(['incoming-change:conditional-formatting']);
    const same = merge(undefined, base(), base());
    expect(blockers(same.write(same.resolveAll('current')))).toEqual([]);
  });

  it('ignores ranges that only grew over rows incoming inserted', () => {
    const grown = book(sheet([['Name', 'Qty'], ['a', 1], ['new', 9], ['b', 2], ['c', 3]], { conditionalFormatting: [{ sqref: 'B2:B5', greaterThan: 1 }] }), sheet([['X'], [1], [2]], {}, 'T', 2));
    const plain = book(sheet([['Name', 'Qty'], ['a', 1], ['b', 2], ['c', 3]], { conditionalFormatting: [{ sqref: 'B2:B4', greaterThan: 1 }] }), sheet([['X'], [1], [2]], {}, 'T', 2));
    const r = merge(plain, plain, grown);
    const bytes = written(r.write(r.resolveAll('incoming')));
    // Current's format is kept and grows over the inserted row.
    expect(part(bytes, 'xl/worksheets/sheet1.xml')).toContain('<conditionalFormatting sqref="B2:B5">');
  });
});

describe('incoming changes to pivot tables, comments and workbook parts', () => {
  const data = sheet([['Region', 'Amount'], ['North', 1], ['South', 2]], {}, 'Data', 1);
  const pivot = sheet([['T']], { pivot: { name: 'P', sourceSheet: 'Data', sourceLastRow: 2, sourceLastCol: 1, rowField: 0, dataField: 1, at: { row: 2, col: 0 } } }, 'Pivot', 2);
  const base = (): Uint8Array => buildWorkbook(book(data, pivot));
  const cases: [string, () => Uint8Array][] = [
    ['pivot-cache', () => patchZip(base(), { 'xl/pivotCache/pivotCacheDefinition1.xml': (old) => old.replace('ref="A1:B3"', 'ref="A1:B2"') })],
    ['pivot-table', () => patchZip(base(), { 'xl/pivotTables/pivotTable1.xml': (old) => old.replace('dataCaption="Values"', 'dataCaption="Totals"') })],
    [
      'comments',
      () =>
        patchZip(base(), {
          'xl/threadedComments/threadedComment1.xml': '<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"><threadedComment ref="A2" id="{1}"><text>t</text></threadedComment></ThreadedComments>',
          'xl/worksheets/_rels/sheet1.xml.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.microsoft.com/office/2017/10/relationships/threadedComment" Target="../threadedComments/threadedComment1.xml"/></Relationships>',
          '[Content_Types].xml': (old) => old.replace('</Types>', '<Override PartName="/xl/threadedComments/threadedComment1.xml" ContentType="application/vnd.ms-excel.threadedcomments+xml"/></Types>'),
        }),
    ],
    [
      'workbook-part',
      () =>
        patchZip(base(), {
          'xl/theme/theme1.xml': '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="T"/>',
          'xl/_rels/workbook.xml.rels': (old) => old.replace('</Relationships>', '<Relationship Id="rId77" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/></Relationships>'),
          '[Content_Types].xml': (old) => old.replace('</Types>', '<Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/></Types>'),
        }),
    ],
    ['autofilter', () => patchZip(base(), { 'xl/worksheets/sheet1.xml': (old) => old.replace('<pageMargins', '<autoFilter ref="A1:B3"><filterColumn colId="1"><filters><filter val="1"/></filters></filterColumn></autoFilter><pageMargins') })],
    ['sheet-settings', () => patchZip(base(), { 'xl/worksheets/sheet1.xml': (old) => old.replace('</worksheet>', '<rowBreaks count="1"><brk id="2" man="1"/></rowBreaks></worksheet>') })],
    ['column-format', () => patchZip(base(), { 'xl/worksheets/sheet1.xml': (old) => old.replace('<sheetData>', '<cols><col min="2" max="2" width="9" style="2" customWidth="1"/></cols><sheetData>') })],
  ];

  it.each(cases)('%s', (change, build) => {
    const r = merge(base(), base(), build());
    expect(blockers(r.write(r.resolveAll('current')))).toEqual([`incoming-change:${change}`]);
  });

  it('ignores settings of a sheet the result drops', () => {
    const withoutPivot = buildWorkbook(book(data));
    const changed = patchZip(base(), { 'xl/worksheets/sheet2.xml': (old) => old.replace('<pageMargins', '<sheetProtection sheet="1"/><pageMargins') });
    const r = merge(base(), withoutPivot, changed);
    const out = r.write(r.resolveAll('current'));
    expect(blockers(out)).toEqual(expect.not.arrayContaining(['incoming-change:sheet-settings']));
  });
});

describe('incoming changes on inserted rows and row formats', () => {
  const rows = [['H'], ['a'], ['b']];
  it('reports a note on a row incoming inserted', () => {
    const base = buildWorkbook({ sheets: [{ name: 'S', sheetId: 1, rows }] });
    const incoming = buildWorkbook({ sheets: [{ name: 'S', sheetId: 1, rows: [['H'], ['new'], ['a'], ['b']], notes: [{ ref: 'A2', author: 'Ira', text: 'n' }] }] });
    const r = merge(base, base, incoming);
    expect(blockers(r.write(r.resolveAll('incoming')))).toEqual(['incoming-change:notes']);
  });

  it('reports a custom row style incoming set on a row current kept', () => {
    const base = buildWorkbook({ sheets: [{ name: 'S', sheetId: 1, rows }] });
    const incoming = patchZip(base, { 'xl/worksheets/sheet1.xml': (old) => old.replace('<row r="2">', '<row r="2" s="2" customFormat="1">') });
    const r = merge(base, base, incoming);
    expect(blockers(r.write(r.resolveAll('current')))).toEqual(['incoming-change:row-format']);
  });
});

describe('incoming changes to pictures', () => {
  const IMAGE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';
  const png = (n: number): Uint8Array => Uint8Array.of(0x89, 0x50, 0x4e, 0x47, n);
  const withBackground = (n: number): Uint8Array =>
    patchZip(buildWorkbook({ sheets: [{ name: 'S', sheetId: 1, rows: [['H'], [1]] }] }), {
      'xl/media/image1.png': png(n),
      'xl/worksheets/sheet1.xml': (old) => old.replace('</worksheet>', '<picture r:id="rId1"/></worksheet>'),
      'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${IMAGE}" Target="../media/image1.png"/></Relationships>`,
      '[Content_Types].xml': (old) => old.replace('</Types>', '<Default Extension="png" ContentType="image/png"/></Types>'),
    });
  const withPicture = (n: number): Uint8Array =>
    patchZip(buildWorkbook({ sheets: [{ name: 'S', sheetId: 1, rows: [['k', 'v'], ['a', 1]], chart: { title: 'c', from: { row: 1, col: 3 }, to: { row: 4, col: 6 }, firstRow: 1, lastRow: 1, categoryCol: 0, valueCol: 1, seriesNameRow: 0 } }] }), {
      'xl/media/image1.png': png(n),
      'xl/drawings/drawing1.xml': (old) =>
        old.replace(
          '</xdr:wsDr>',
          '<xdr:oneCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="1" cy="1"/><xdr:pic><xdr:blipFill><a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="rId9"/></xdr:blipFill></xdr:pic><xdr:clientData/></xdr:oneCellAnchor></xdr:wsDr>',
        ),
      'xl/drawings/_rels/drawing1.xml.rels': (old) => old.replace('</Relationships>', `<Relationship Id="rId9" Type="${IMAGE}" Target="../media/image1.png"/></Relationships>`),
      '[Content_Types].xml': (old) => old.replace('</Types>', '<Default Extension="png" ContentType="image/png"/></Types>'),
    });

  it('reports a changed sheet background', () => {
    const r = merge(withBackground(1), withBackground(1), withBackground(2));
    expect(blockers(r.write(r.resolveAll('current')))).toEqual(['incoming-change:sheet-settings']);
  });

  it('reports a changed picture in a drawing', () => {
    const r = merge(withPicture(1), withPicture(1), withPicture(2));
    expect(blockers(r.write(r.resolveAll('current')))).toEqual(['incoming-change:drawing']);
    const same = merge(withPicture(1), withPicture(1), withPicture(1));
    expect(blockers(same.write(same.resolveAll('current')))).toEqual([]);
  });

  it('copies a picture once when a copied sheet refers to it twice', () => {
    const base = buildWorkbook({ sheets: [{ name: 'A', sheetId: 1, rows: [['a']] }] });
    const incoming = patchZip(buildWorkbook({ sheets: [{ name: 'A', sheetId: 1, rows: [['a']] }, { name: 'B', sheetId: 2, rows: [['b']] }] }), {
      'xl/media/image1.png': png(1),
      'xl/worksheets/sheet2.xml': (old) => old.replace('</worksheet>', '<picture r:id="rId1"/></worksheet>'),
      'xl/worksheets/_rels/sheet2.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${IMAGE}" Target="../media/image1.png"/><Relationship Id="rId2" Type="${IMAGE}" Target="../media/image1.png"/></Relationships>`,
      '[Content_Types].xml': (old) => old.replace('</Types>', '<Default Extension="png" ContentType="image/png"/></Types>'),
    });
    const r = merge(base, base, incoming);
    const bytes = written(r.write(r.resolveAll('incoming')));
    expect(Object.keys(unzipSync(bytes)).filter((p) => p.startsWith('xl/media/'))).toEqual(['xl/media/image1.png']);
  });
});

describe('validation and copying details', () => {
  it('validates sheets with gaps between cells', () => {
    const sparse = (v: number): WorkbookSpec => book(sheet([['a', null, 'c'], [null, v]]));
    const r = merge(sparse(1), sparse(1), sparse(2));
    const out = r.write(r.resolveAll('incoming'));
    expect(out.ok && validateWorkbook(out.bytes, out.expected)).toEqual([]);
  });

  it('keeps external links of parts copied with an added sheet', () => {
    const base = buildWorkbook(book(sheet([['a']], {}, 'A', 1)));
    const incoming = patchZip(buildWorkbook(book(sheet([['a']], {}, 'A', 1), sheet([['k', 'v'], ['x', 1]], { chart: { title: 'c', from: { row: 1, col: 3 }, to: { row: 4, col: 6 }, firstRow: 1, lastRow: 1, categoryCol: 0, valueCol: 1, seriesNameRow: 0 } }, 'B', 2))), {
      'xl/drawings/_rels/drawing1.xml.rels': (old) => old.replace('</Relationships>', '<Relationship Id="rId8" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/" TargetMode="External"/></Relationships>'),
    });
    const r = merge(base, base, incoming);
    const bytes = written(r.write(r.resolveAll('incoming')));
    const rels = Object.keys(unzipSync(bytes)).filter((p) => p.startsWith('xl/drawings/_rels/'));
    expect(rels).toHaveLength(1);
    expect(part(bytes, rels[0] as string)).toContain('Target="https://example.com/" TargetMode="External"');
  });
});
