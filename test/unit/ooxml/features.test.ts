import { describe, expect, it } from 'vitest';
import type { Conflict } from '../../../src/engine';
import { validateWorkbook, writeMergedWorkbook } from '../../../src/ooxml';
import { readWorkbook as readIndependently, packageProblems } from '../fixtures/readback';
import { buildWorkbook, Styles, type SheetSpec, type WorkbookSpec } from '../../fixtures/generator/workbook';
import { blockers, merge, part, patchZip, written } from './mergeHelpers';

const X14 = 'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"';
const NS = `xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ${X14}`;
const inline = (ref: string, text: string): string => `<c r="${ref}" t="inlineStr"><is><t>${text}</t></is></c>`;
const isInsertion = (c: Conflict): boolean => c.scope === 'rows' && c.base.start === c.base.end;

/** A worksheet whose markup refers to its cells in every way the writer handles. */
function kitchenSink(variant: 'base' | 'inserted' | 'deleted'): Uint8Array {
  const shift = variant === 'inserted' ? 1 : 0;
  const R = (n: number): number => (n <= 2 ? n : n + shift);
  const data: [string, number, string][] = [
    ['a', 1, 'x'],
    ['b', 2, 'x'],
    ['c', 3, 'y'],
    ['d', 4, 'x'],
    ['e', 5, 'z'],
  ];
  const rows = [`<row r="1">${inline('A1', 'H1')}${inline('B1', 'H2')}${inline('C1', 'H3')}</row>`];
  let r = 2;
  data.forEach(([a, b, c], i) => {
    if (variant === 'deleted' && i === 3) {
      return;
    }
    const attrs = i === 2 ? ' ht="30" customHeight="1"' : '';
    rows.push(`<row r="${r}"${attrs}>${inline(`A${r}`, a)}<c r="B${r}"><v>${b}</v></c>${inline(`C${r}`, c)}</row>`);
    r++;
    if (variant === 'inserted' && i === 0) {
      rows.push(`<row r="${r}">${inline(`A${r}`, 'new')}<c r="B${r}"><v>9</v></c>${inline(`C${r}`, 'y')}</row>`);
      r++;
    }
  });
  const xml =
    `<worksheet ${NS}><sheetPr><tabColor rgb="FF0000FF"/></sheetPr><dimension ref="A1:C${R(6)}"/>` +
    `<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A${R(5)}" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="B${R(5)}" sqref="B${R(5)}:B${R(6)}"/></sheetView></sheetViews>` +
    '<sheetFormatPr defaultRowHeight="15"/><cols><col min="1" max="2" width="12" customWidth="1"/><col min="3" max="3" width="20" customWidth="1"/></cols>' +
    `<sheetData>${rows.join('')}</sheetData>` +
    `<protectedRanges><protectedRange sqref="A${R(5)}:B${R(6)}" name="P"/></protectedRanges>` +
    `<autoFilter ref="A1:C${R(6)}"><filterColumn colId="2"><filters><filter val="x"/></filters></filterColumn><sortState ref="A2:C${R(6)}"><sortCondition ref="C2:C${R(6)}"/></sortState></autoFilter>` +
    `<mergeCells count="1"><mergeCell ref="A${R(7)}:B${R(7)}"/></mergeCells>` +
    `<hyperlinks><hyperlink ref="A${R(3)}" location="S!C${R(5)}" display="go"/></hyperlinks>` +
    '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>' +
    `<rowBreaks count="1" manualBreakCount="1"><brk id="${R(5) - 1}" max="16383" man="1"/></rowBreaks>` +
    `<ignoredErrors><ignoredError sqref="C${R(5)}" numberStoredAsText="1"/></ignoredErrors><cellWatches><cellWatch r="C${R(5)}"/></cellWatches>` +
    `<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}"><x14:conditionalFormattings><x14:conditionalFormatting><x14:cfRule type="expression" priority="1" id="{00000000-0000-0000-0000-000000000001}"><xm:f>C${R(5)}&gt;1</xm:f></x14:cfRule><xm:sqref>C${R(5)}:C${R(6)}</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>` +
    '</worksheet>';
  return patchZip(buildWorkbook({ sheets: [{ name: 'S', sheetId: 1, rows: [['A']] }] }), { 'xl/worksheets/sheet1.xml': xml });
}

describe('worksheet markup moves with the rows', () => {
  it('shifts every reference when incoming inserts a row', () => {
    const r = merge(kitchenSink('base'), kitchenSink('base'), kitchenSink('inserted'));
    const out = r.write(r.resolveAll('incoming'));
    const bytes = written(out);
    const sheet = part(bytes, 'xl/worksheets/sheet1.xml');
    for (const fragment of [
      '<dimension ref="A1:C7"/>',
      'topLeftCell="A6"',
      'activeCell="B6" sqref="B6:B7"',
      '<protectedRange sqref="A6:B7" name="P"/>',
      '<autoFilter ref="A1:C7"><filterColumn colId="2">',
      '<sortState ref="A2:C7"><sortCondition ref="C2:C7"/>',
      '<mergeCell ref="A8:B8"/>',
      '<hyperlink ref="A4" location="S!C6" display="go"/>',
      '<brk id="5" max="16383" man="1"/>',
      '<ignoredError sqref="C6" numberStoredAsText="1"/>',
      '<cellWatch r="C6"/>',
      '<xm:f>C6&gt;1</xm:f>',
      '<xm:sqref>C6:C7</xm:sqref>',
      '<row r="5" ht="30" customHeight="1">',
    ]) {
      expect(sheet).toContain(fragment);
    }
    expect(out.ok && validateWorkbook(bytes, out.expected)).toEqual([]);
    expect(packageProblems(bytes)).toEqual([]);
  });

  it('drops or reports what refers to rows the merge deletes', () => {
    const r = merge(kitchenSink('base'), kitchenSink('base'), kitchenSink('deleted'));
    const session = r.resolveAll('incoming');
    const preview = writeMergedWorkbook(r.sources, session, 'preview');
    const sheet = part(written(preview), 'xl/worksheets/sheet1.xml');
    expect(sheet).not.toContain('<pane ySplit="1" topLeftCell');
    expect(sheet).not.toContain('rowBreaks');
    expect(sheet).not.toContain('ignoredErrors');
    expect(sheet).not.toContain('cellWatch r=');
    expect(sheet).toContain('<autoFilter ref="A1:C5">');
    expect(sheet).toContain('<mergeCell ref="A6:B6"/>');
    expect(sheet).toContain('<xm:sqref>C5:C5</xm:sqref>');
    expect(preview.ok && preview.warnings.map((w) => w.code)).toEqual(expect.arrayContaining(['reference-removed']));
    expect(blockers(r.write(session))).toEqual(expect.arrayContaining(['reference-removed']));
  });

  it('blocks controls and scenarios on a sheet whose rows move', () => {
    const add = (bytes: Uint8Array): Uint8Array => patchZip(bytes, { 'xl/worksheets/sheet1.xml': (old) => old.replace('<pageMargins', '<scenarios><scenario name="s" count="1"><inputCells r="B2" val="1"/></scenario></scenarios><pageMargins') });
    const r = merge(add(kitchenSink('base')), add(kitchenSink('base')), add(kitchenSink('inserted')));
    expect(blockers(r.write(r.resolveAll('incoming')))).toEqual(['unsupported-part']);
  });
});

describe('cells and formulas in rewritten sheets', () => {
  const sheetXml = (inserted: boolean): Uint8Array => {
    const o = inserted ? 1 : 0;
    const extra = inserted ? '<row r="2"><c r="A2" t="inlineStr"><is><t>new</t></is></c></row>' : '';
    return patchZip(buildWorkbook({ sheets: [{ name: 'S', sheetId: 1, rows: [['A']] }] }), {
      'xl/worksheets/sheet1.xml':
        `<worksheet ${NS}><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>A</t></is></c></row>${extra}` +
        `<row r="${2 + o}"><c r="A${2 + o}"><f t="array" ref="A${2 + o}:A${3 + o}">B${2 + o}:B${3 + o}*2</f><v>2</v></c><c r="B${2 + o}"><v>1</v></c><c r="D${2 + o}"><f t="dataTable" ref="D${2 + o}:D${3 + o}" dt2D="0" dtr="0" r1="B${2 + o}"/><v>1</v></c><c r="H${2 + o}" s="1"/></row>` +
        `<row r="${3 + o}"><c r="A${3 + o}"><v>4</v></c><c r="B${3 + o}"><v>2</v></c><c r="D${3 + o}"><v>2</v></c></row></sheetData></worksheet>`,
    });
  };

  it('moves array formulas and data tables as blocks and keeps formatting-only cells', () => {
    const r = merge(sheetXml(false), sheetXml(false), sheetXml(true));
    const sheet = part(written(r.write(r.resolveAll('incoming'))), 'xl/worksheets/sheet1.xml');
    expect(sheet).toContain('<f t="array" ref="A3:A4">B3:B4*2</f>');
    expect(sheet).toContain('<f t="dataTable" ref="D3:D4" dt2D="0" dtr="0" r1="B3"></f>');
    expect(sheet).toContain('<c r="H3" s="1"/>');
  });
});

describe('columns', () => {
  it('rebuilds column widths when incoming inserts a column', () => {
    const spec = (withDept: boolean): WorkbookSpec => ({
      sheets: [
        {
          name: 'Staff',
          sheetId: 1,
          rows: withDept ? [['ID', 'Name', 'Department', 'Salary'], [1, 'Ira', 'Ops', 10]] : [['ID', 'Name', 'Salary'], [1, 'Ira', 10]],
          columnWidths: withDept ? [5, 15, 25, 10] : [5, 15, 10],
        },
      ],
    });
    const r = merge(spec(false), spec(false), spec(true));
    const sheet = part(written(r.write(r.resolveAll('incoming'))), 'xl/worksheets/sheet1.xml');
    expect(sheet).toContain('<cols><col min="1" max="1" width="5" customWidth="1"/><col min="2" max="2" width="15" customWidth="1"/><col min="3" max="3" width="25" customWidth="1"/><col min="4" max="4" width="10" customWidth="1"/></cols>');
    const dropped = r.write(r.resolveAll('current'));
    expect(part(written(dropped), 'xl/worksheets/sheet1.xml')).toContain('width="10"');
  });
});

describe('copying sheets from incoming', () => {
  const data: SheetSpec = { name: 'Data', sheetId: 1, rows: [['K', 'V'], ['a', 1], ['b', 2]], notes: [{ ref: 'A2', author: 'Ira', text: 'n' }] };
  const added: SheetSpec = {
    name: 'New',
    sheetId: 1,
    rows: [['Item', 'Qty'], ['x', { v: 3, s: Styles.highlight }], ['y', 4]],
    notes: [{ ref: 'A3', author: 'Ben', text: 'm' }],
    hyperlinks: [{ ref: 'A2', target: 'https://example.com/a' }],
    table: { name: 'NewTable', ref: 'A1:B3' },
    chart: { title: 'Qty', from: { row: 1, col: 3 }, to: { row: 8, col: 8 }, firstRow: 1, lastRow: 2, categoryCol: 0, valueCol: 1, seriesNameRow: 0 },
  };

  it('copies the sheet with its table, chart, notes, hyperlinks and local names', () => {
    const base: WorkbookSpec = { sheets: [data] };
    const incoming: WorkbookSpec = { sheets: [{ ...data, sheetId: 2 }, added], definedNames: [{ name: 'Local', ref: 'New!$B$2:$B$3', localSheetId: 1 }], extendedStyles: true };
    const r = merge(base, base, incoming);
    const bytes = written(r.write(r.resolveAll('incoming')));
    expect(packageProblems(bytes)).toEqual([]);
    const wb = readIndependently(bytes);
    expect(wb.sheets.map((s) => s.name)).toEqual(['Data', 'New']);
    expect(wb.sheets[1]?.rows).toEqual([
      ['Item', 'Qty'],
      ['x', 3],
      ['y', 4],
    ]);
    const workbook = part(bytes, 'xl/workbook.xml');
    expect(workbook).toContain('<definedName name="Local" localSheetId="1">New!$B$2:$B$3</definedName>');
    expect(workbook).toContain('name="New" sheetId="2"');
    const newSheet = wb.sheets[1]?.part ?? '';
    const rels = part(bytes, newSheet.replace('worksheets/', 'worksheets/_rels/') + '.rels');
    expect(rels).toContain('TargetMode="External"');
    const vml = Object.keys(wb.parts).filter((p) => p.endsWith('.vml'));
    expect(vml).toHaveLength(2);
    // Each note drawing keeps its own shape-id block.
    expect(new Set(vml.map((p) => /data="(\d+)"/.exec(part(bytes, p))?.[1])).size).toBe(2);
    expect(Object.keys(wb.parts).filter((p) => p.startsWith('xl/charts/'))).toHaveLength(1);
    expect(part(bytes, 'xl/styles.xml')).toContain('0.0%');
  });
});

describe('workbook part edits', () => {
  it('adds calcPr when missing, keeps chart sheets in place and clamps the active tab', () => {
    const chartsheet = (bytes: Uint8Array): Uint8Array =>
      patchZip(bytes, {
        'xl/chartsheets/sheet1.xml': '<chartsheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetViews><sheetView workbookViewId="0"/></sheetViews></chartsheet>',
        'xl/workbook.xml': (old) => old.replace('<calcPr calcId="191029"/>', '').replace('activeTab="0"', 'activeTab="2"').replace('</sheets>', '<sheet name="Graph" sheetId="9" r:id="rId90"/></sheets>'),
        'xl/_rels/workbook.xml.rels': (old) => old.replace('</Relationships>', '<Relationship Id="rId90" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartsheet" Target="chartsheets/sheet1.xml"/></Relationships>'),
        '[Content_Types].xml': (old) => old.replace('</Types>', '<Override PartName="/xl/chartsheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml"/></Types>'),
      });
    const spec = (rows: SheetSpec['rows']): Uint8Array => chartsheet(buildWorkbook({ sheets: [{ name: 'A', sheetId: 1, rows }, { name: 'B', sheetId: 2, rows: [['b']] }] }));
    const base = spec([['a'], [1]]);
    const r = merge(base, base, spec([['a'], [2]]));
    const bytes = written(r.write(r.resolveAll('incoming')));
    const workbook = part(bytes, 'xl/workbook.xml');
    expect(workbook).toMatch(/<sheet name="A"[^>]*\/><sheet name="B"[^>]*\/><sheet name="Graph"/);
    expect(workbook).toContain('<calcPr fullCalcOnLoad="1"/>');
    expect(workbook).toContain('activeTab="2"');
    const removed = merge(base, base, chartsheet(buildWorkbook({ sheets: [{ name: 'B', sheetId: 2, rows: [['b']] }] })));
    // The active Graph sheet stays active at its new position.
    expect(part(written(removed.write(removed.resolveAll('incoming'))), 'xl/workbook.xml')).toContain('activeTab="1"');
  });

  it('creates the shared string table when current has none', () => {
    const noStrings = (bytes: Uint8Array): Uint8Array =>
      patchZip(bytes, {
        'xl/sharedStrings.xml': null,
        'xl/worksheets/sheet1.xml': (old) => old.replace(/<c r="A1" s="1" t="s"><v>0<\/v><\/c>/, '<c r="A1" s="1" t="inlineStr"><is><t>H</t></is></c>'),
        'xl/_rels/workbook.xml.rels': (old) => old.replace(/<Relationship[^>]*sharedStrings[^>]*\/>/, ''),
        '[Content_Types].xml': (old) => old.replace(/<Override[^>]*sharedStrings[^>]*\/>/, ''),
      });
    const base = noStrings(buildWorkbook({ sheets: [{ name: 'S', sheetId: 1, rows: [['H'], [1]] }] }));
    const incoming = buildWorkbook({ sheets: [{ name: 'S', sheetId: 1, rows: [['H'], [1], ['text']] }] });
    const r = merge(base, base, incoming);
    const bytes = written(r.write(r.resolveAll('incoming')));
    expect(part(bytes, 'xl/sharedStrings.xml')).toContain('<t>text</t>');
    expect(part(bytes, 'xl/_rels/workbook.xml.rels')).toContain('sharedStrings.xml');
    expect(readIndependently(bytes).sheets[0]?.rows).toEqual([['H'], [1], ['text']]);
  });
});

describe('insertions next to rows from both sides', () => {
  it('imports the style of rows taken from incoming', () => {
    const base = buildWorkbook({ sheets: [{ name: 'S', sheetId: 1, rows: [['H'], [1]] }] });
    const incoming = patchZip(buildWorkbook({ sheets: [{ name: 'S', sheetId: 1, rows: [['H'], [1], [{ v: 2, s: Styles.highlight }]] }], extendedStyles: true }), { 'xl/worksheets/sheet1.xml': (old) => old.replace('<row r="3">', '<row r="3" s="6" customFormat="1">') });
    const r = merge(base, base, incoming);
    const out = r.write(r.resolveAll((c) => (isInsertion(c) ? 'incoming' : 'current')));
    const sheet = part(written(out), 'xl/worksheets/sheet1.xml');
    expect(sheet).toContain('<row r="3" s="6" customFormat="1"><c r="A3" s="6">');
  });
});
