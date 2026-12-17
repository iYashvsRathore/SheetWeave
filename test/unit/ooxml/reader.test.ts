import { strToU8 } from 'fflate';
import { describe, expect, it } from 'vitest';
import { displayText, type WorkbookModel } from '../../../src/engine';
import { ARRAY_MEMBER_FORMULA, detectFileKind, readWorkbook } from '../../../src/ooxml';
import { compoundFileStreams } from '../../../src/ooxml/detect';
import { buildScenarioFiles, INVALID_FIXTURES, SCENARIOS } from '../../fixtures/generator/index';
import { buildZipBomb, replaceZipParts } from '../../fixtures/generator/invalid';
import { buildWorkbook } from '../../fixtures/generator/workbook';
import { workbookModel } from '../engine/fixtureModel';

const errorCode = (fn: () => unknown): string => {
  try {
    fn();
  } catch (error: unknown) {
    return (error as { code?: string }).code ?? String(error);
  }
  return 'no error';
};

const simple = (): Uint8Array => buildWorkbook({ sheets: [{ name: 'S', sheetId: 1, rows: [['A', 'B'], [1, 2]] }] });
const NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"';
const withSheet = (sheetData: string, extra = ''): Uint8Array =>
  replaceZipParts(simple(), { 'xl/worksheets/sheet1.xml': `<worksheet ${NS}><sheetData>${sheetData}</sheetData>${extra}</worksheet>` });

describe('invalid inputs', () => {
  const expected: Record<string, string> = {
    'corrupt-truncated.xlsx': 'EMR0201',
    'not-a-zip.xlsx': 'EMR0200',
    'encrypted.xlsx': 'EMR0202',
    'legacy.xls': 'EMR0203',
    'binary.xlsb': 'EMR0204',
    'billion-laughs.xlsx': 'EMR0206',
    'external-entity.xlsx': 'EMR0206',
  };
  it.each(INVALID_FIXTURES.filter((f) => f.fileName !== 'zip-bomb.xlsx').map((f) => [f.fileName, f] as const))('%s is rejected with its own code', (name, fixture) => {
    expect(errorCode(() => readWorkbook(fixture.build()))).toBe(expected[name]);
  });

  it('stops a zip bomb at the size limit', () => {
    const bomb = buildZipBomb(48 * 1024 * 1024);
    expect(errorCode(() => readWorkbook(bomb, { limits: { maxEntries: 100, maxEntryBytes: 32 * 1024 * 1024, maxTotalBytes: 64 * 1024 * 1024, maxRatio: 400, ratioThresholdBytes: 1 << 20 } }))).toBe('EMR0205');
    expect(errorCode(() => readWorkbook(bomb, { limits: { maxEntries: 100, maxEntryBytes: 1 << 30, maxTotalBytes: 1 << 30, maxRatio: 20, ratioThresholdBytes: 1 << 20 } }))).toBe('EMR0205');
  });

  it('classifies compound files and other bytes', () => {
    expect(detectFileKind(strToU8('PK\u0003\u0004'))).toBe('zip');
    expect(detectFileKind(new Uint8Array(10))).toBe('unknown');
    const cfb = new Uint8Array(1024);
    cfb.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
    expect(detectFileKind(cfb)).toBe('legacy');
    expect(compoundFileStreams(cfb)).toEqual([]);
  });

  it('rejects workbooks that are not regular spreadsheets', () => {
    const strict = replaceZipParts(simple(), { '_rels/.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>' });
    expect(errorCode(() => readWorkbook(strict))).toBe('EMR0208');
    const noMain = replaceZipParts(simple(), { '_rels/.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>' });
    expect(errorCode(() => readWorkbook(noMain))).toBe('EMR0207');
    const docx = replaceZipParts(simple(), {
      '[Content_Types].xml': new TextDecoder()
        .decode(readWorkbook(simple()).pkg.read('[Content_Types].xml'))
        .replace('spreadsheetml.sheet.main+xml', 'wordprocessingml.document.main+xml'),
    });
    expect(errorCode(() => readWorkbook(docx))).toBe('EMR0208');
    const noSheets = replaceZipParts(simple(), { 'xl/workbook.xml': `<workbook ${NS}/>` });
    expect(errorCode(() => readWorkbook(noSheets))).toBe('EMR0207');
    const badSheet = replaceZipParts(simple(), { 'xl/workbook.xml': `<workbook ${NS} xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId99"/></sheets></workbook>` });
    expect(errorCode(() => readWorkbook(badSheet))).toBe('EMR0207');
    expect(errorCode(() => readWorkbook(replaceZipParts(simple(), { 'xl/worksheets/sheet1.xml': `<chartsheet ${NS}/>` })))).toBe('EMR0207');
  });
});

describe('readWorkbook', () => {
  const text = (model: WorkbookModel): string[][][] => model.sheets.map((sheet) => sheet.rows.map((row) => row.map((c) => (c === null ? '' : `${displayText(c)}|${c.formula ?? ''}`))));

  it.each(SCENARIOS.filter((s) => s.inSampleRepo && s.id !== 'rich-features').map((s) => [s.id, s] as const))('reads %s like the independent reader', (_id, scenario) => {
    for (const bytes of Object.values(buildScenarioFiles(scenario))) {
      expect(text(readWorkbook(bytes).model)).toEqual(text(workbookModel(bytes)));
    }
  });

  it('expands shared formulas and leaves pivot table output out of the model', () => {
    const wb = readWorkbook(buildScenarioFiles(SCENARIOS.find((s) => s.id === 'rich-features') as never).base as Uint8Array);
    const orders = wb.sheets.find((s) => s.name === 'Orders');
    expect(orders?.cells[2]?.[4]?.formula).toBe('ROUND(D3*0.2,2)');
    expect(orders?.cells[2]?.[4]?.f?.type).toBe('shared');
    const pivot = wb.sheets.find((s) => s.name === 'Pivot');
    expect(pivot?.pivotAreas).toEqual([{ top: 2, left: 0, bottom: 7, right: 1 }]);
    expect(pivot?.cells[3]?.[1]).not.toBeNull();
    expect(pivot?.model.rows[3]?.[1]).toBeNull();
    expect(pivot?.model.rows[0]?.[0]).not.toBeNull();
    expect(wb.sheets.find((s) => s.name === 'Customers')?.tables).toEqual([{ part: 'xl/tables/table1.xml', name: 'CustomersTable', ref: { top: 0, left: 0, bottom: 20, right: 3 } }]);
  });

  it('reads every cell type, array formulas, data tables and positions without references', () => {
    const wb = readWorkbook(
      withSheet(
        '<row><c t="inlineStr"><is><r><t>rich </t></r><r><t>text</t></r><rPh><t>x</t></rPh></is></c><c t="b"><v>1</v></c><c t="e"><v>#N/A</v></c><c t="str"><f>"a"&amp;"b"</f><v>ab</v></c><c t="d"><v>2026-01-01</v></c><c s="0"/></row>' +
          '<row r="3" ht="30" customHeight="1" spans="1:3"><c r="A3"><f t="array" ref="A3:A4">SUM(B1:B2*2)</f><v>4</v></c><c r="C3"><f t="dataTable" ref="C3:C4" dt2D="0" dtr="0" r1="A1"/><v>1</v></c><c r="D3"><v></v></c></row>' +
          '<row r="4"><c r="A4"><v>2</v></c><c r="C4"><v>2</v></c></row>',
      ),
    );
    const sheet = wb.sheets[0];
    const value = (r: number, c: number): unknown => sheet?.cells[r]?.[c]?.value;
    expect([value(0, 0), value(0, 1), value(0, 2), value(0, 3), value(0, 4), value(0, 5)]).toEqual([
      { type: 'string', value: 'rich text' },
      { type: 'boolean', value: true },
      { type: 'error', value: '#N/A' },
      { type: 'string', value: 'ab' },
      { type: 'string', value: '2026-01-01' },
      { type: 'blank' },
    ]);
    expect(sheet?.rowAttrs[2]).toEqual([
      ['ht', '30'],
      ['customHeight', '1'],
    ]);
    expect(sheet?.cells[1]).toEqual([]);
    expect(sheet?.cells[3]?.[0]?.formula).toBe(ARRAY_MEMBER_FORMULA);
    expect(sheet?.cells[2]?.[2]?.formula).toBe('TABLE(A1,)');
    expect(sheet?.cells[3]?.[2]?.formula).toBe(ARRAY_MEMBER_FORMULA);
    expect(sheet?.cells[2]?.[3]?.value).toEqual({ type: 'blank' });
    expect(sheet?.arrayAreas).toHaveLength(2);
  });

  it('adds a sheetData placeholder when a worksheet has none', () => {
    const wb = readWorkbook(replaceZipParts(simple(), { 'xl/worksheets/sheet1.xml': `<worksheet ${NS}><pageMargins left="1" right="1" top="1" bottom="1" header="0" footer="0"/></worksheet>` }));
    expect(wb.sheets[0]?.cells).toEqual([]);
    expect(wb.sheets[0]?.dom.children.map((c) => (c.kind === 'element' ? c.name : c.kind))).toEqual(['sheetData', 'pageMargins']);
  });

  it.each([
    ['<row r="2"/><row r="1"/>', 'out of order'],
    ['<row><c r="B1"/><c r="A1"/></row>', 'out of order'],
    ['<row r="1"><c r="A2"/></row>', 'does not match'],
    ['<row><c t="s"><v>99</v></c></row>', 'shared string'],
    ['<row><c><v>abc</v></c></row>', 'invalid number'],
    ['<row><c r="A1"><f t="shared" si="7"/></c></row>', 'master'],
    ['<x/>', 'unexpected element in sheetData'],
    ['<row><x/></row>', 'unexpected element in a row'],
  ])('rejects malformed cell data %s', (data, message) => {
    expect(() => readWorkbook(withSheet(data))).toThrow(new RegExp(message));
  });

  it('keeps unknown cell children and attributes for the writer', () => {
    const wb = readWorkbook(withSheet('<row><c r="A1" cm="1" s="1"><f>1+1</f><v>2</v><extLst><ext uri="x"><y a="1"/></ext></extLst></c></row>'));
    const cell = wb.sheets[0]?.cells[0]?.[0];
    expect(cell?.attrs).toEqual([['cm', '1']]);
    expect(cell?.extra.map((e) => e.name)).toEqual(['extLst']);
    expect(cell?.s).toBe(1);
    expect(cell?.style).toBe(wb.styles.fingerprint(1));
  });
});
