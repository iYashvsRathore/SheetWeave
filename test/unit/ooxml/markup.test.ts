import { describe, expect, it } from 'vitest';
import { readWorkbook, writeMergedWorkbook } from '../../../src/ooxml';
import { Package } from '../../../src/ooxml/package';
import { StyleImporter, Styles } from '../../../src/ooxml/styles';
import { buildWorkbook } from '../../fixtures/generator/workbook';
import { blockers, merge, part, patchZip, written } from './mergeHelpers';

/** Valid markup that Excel and other producers write less often. */

const NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const simple = (): Uint8Array => buildWorkbook({ sheets: [{ name: 'S', sheetId: 1, rows: [['A']] }] });
const withSheet = (xml: string): Uint8Array => patchZip(simple(), { 'xl/worksheets/sheet1.xml': xml });

describe('reader', () => {
  it('reads lower-case references, prefixed namespaces and sparse values', () => {
    const wb = readWorkbook(
      withSheet(
        '<x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><x:sheetData><x:row r="1">' +
          '<x:c r="b1" t="str"/><x:c r="c1" t="e"/><x:c r="d1" t="b"><x:v>true</x:v></x:c><x:c r="e1" t="inlineStr"><x:is><x:r><x:rPr/></x:r></x:is></x:c>' +
          '<x:c r="f1"><x:f t="shared" si="3"/><x:v>2</x:v></x:c><x:c r="g1"><x:f t="shared" ref="F1:G1" si="3">A1+1</x:f><x:v>1</x:v></x:c>' +
          '</x:row></x:sheetData></x:worksheet>',
      ),
    );
    const row = wb.sheets[0]?.cells[0];
    expect(row?.slice(1).map((c) => c?.value)).toEqual([
      { type: 'string', value: '' },
      { type: 'error', value: '' },
      { type: 'boolean', value: true },
      { type: 'string', value: '' },
      { type: 'number', value: 2 },
      { type: 'number', value: 1 },
    ]);
    // A shared-formula follower may come before its master.
    expect(row?.[5]?.formula).toBe('#REF!+1');
    expect(row?.[6]?.formula).toBe('A1+1');
    expect(wb.sheets[0]?.sheetData.name).toBe('x:sheetData');
  });

  it('places a missing sheetData in a prefixed worksheet', () => {
    const wb = readWorkbook(withSheet('<x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>'));
    expect(wb.sheets[0]?.dom.children.map((c) => (c.kind === 'element' ? c.name : ''))).toEqual(['x:sheetData']);
  });

  it('rejects malformed cell references and unexpected markup inside values', () => {
    expect(() => readWorkbook(withSheet(`<worksheet ${NS}><sheetData><row r="1"><c r="1A"/></row></sheetData></worksheet>`))).toThrow(/does not match/);
    expect(() => readWorkbook(withSheet(`<worksheet ${NS}><sheetData><row r="1"><c r="ABCD1"/></row></sheetData></worksheet>`))).toThrow(/does not match/);
    expect(() => readWorkbook(withSheet(`<worksheet ${NS}><sheetData><row r="1"><c s="-1"/></row></sheetData></worksheet>`))).toThrow(/out of order/);
    expect(() => readWorkbook(withSheet(`<worksheet ${NS}><sheetData><row r="0"/></sheetData></worksheet>`))).toThrow(/out of order/);
  });

  it('includes page-field rows above a pivot table in its output area', () => {
    const bytes = buildWorkbook({
      sheets: [
        { name: 'Data', sheetId: 1, rows: [['Region', 'Amount'], ['North', 1]] },
        { name: 'Pivot', sheetId: 2, rows: [['T']], pivot: { name: 'P', sourceSheet: 'Data', sourceLastRow: 1, sourceLastCol: 1, rowField: 0, dataField: 1, at: { row: 4, col: 0 } } },
      ],
    });
    const wb = readWorkbook(patchZip(bytes, { 'xl/pivotTables/pivotTable1.xml': (old) => old.replace('<location ', '<location rowPageCount="1" colPageCount="1" ') }));
    expect(wb.sheets[1]?.pivotAreas[0]?.top).toBe(2);
  });

  it('reads tables named only by display name, and workbooks without shared strings or styles', () => {
    const bytes = patchZip(buildWorkbook({ sheets: [{ name: 'S', sheetId: 1, rows: [['H'], [1]], table: { name: 'T', ref: 'A1:A2' } }] }), {
      'xl/tables/table1.xml': (old) => old.replace(' name="T"', ''),
      'xl/sharedStrings.xml': null,
      'xl/styles.xml': null,
      'xl/_rels/workbook.xml.rels': (old) => old.replace(/<Relationship[^>]*sharedStrings[^>]*\/>/, '').replace(/<Relationship[^>]*styles[^>]*\/>/, ''),
      'xl/worksheets/sheet1.xml': (old) => old.replace(/<c r="A1" s="1" t="s"><v>0<\/v><\/c>/, '<c r="A1" t="inlineStr"><is><t>H</t></is></c>'),
    });
    const wb = readWorkbook(bytes);
    expect(wb.sheets[0]?.tables[0]?.name).toBe('T');
    expect(wb.sharedStrings).toBeUndefined();
    expect(wb.stylesPart).toBeUndefined();
  });
});

describe('package', () => {
  it('tolerates content types and relationships with missing attributes', () => {
    const bytes = patchZip(simple(), {
      '[Content_Types].xml': (old) => old.replace('</Types>', '<Default/><Override/></Types>'),
      'xl/_rels/workbook.xml.rels': (old) => old.replace('</Relationships>', '<Relationship/></Relationships>'),
    });
    const pkg = Package.open(bytes);
    expect(pkg.rels('xl/workbook.xml').at(-1)).toEqual({ id: '', type: '', target: 'xl', external: false });
    pkg.ensureDefault('xml', 'other');
    expect(pkg.contentType('a.xml')).toBe('application/xml');
    expect(() => Package.open(patchZip(simple(), { '[Content_Types].xml': null }))).toThrow(/Content_Types/);
  });
});

describe('styles', () => {
  it('handles incomplete style sheets', () => {
    const styles = Styles.parse(
      '<styleSheet xmlns="m"><numFmts><numFmt numFmtId="170"/></numFmts><cellStyleXfs><xf fontId="9"/></cellStyleXfs><cellXfs><xf numFmtId="170" fontId="9"/></cellXfs><cellStyles><cellStyle xfId="0"/><cellStyle xfId="5" name="Missing"/></cellStyles></styleSheet>',
      's',
    );
    expect(styles.numFmtCode(170)).toBe('');
    expect(styles.cellStyleName(0)).toBe('');
    expect(styles.fingerprint(0)).toContain('\u0001');
    expect([...styles.namedStyles().keys()]).toEqual(['']);
    const target = Styles.parse('<styleSheet xmlns="m"><cellXfs count="1"><xf/></cellXfs></styleSheet>', 't');
    const importer = new StyleImporter(target);
    expect(importer.importXf(styles, 0)).toBe(1);
    expect(target.root.children.map((c) => (c.kind === 'element' ? c.name : ''))).toEqual(['numFmts', 'cellXfs']);
  });
});

describe('writer', () => {
  it('rewrites data tables without input cells and array formulas without text', () => {
    const xml = (extra: string): Uint8Array =>
      withSheet(`<worksheet ${NS}><sheetData>${extra}<row r="2"><c r="A2"><f t="array" ref="A2"/><v>1</v></c><c r="B2"><f t="dataTable" ref="B2"/><v>1</v></c></row></sheetData></worksheet>`);
    const r = merge(xml(''), xml(''), xml('<row r="1"><c r="A1"><v>1</v></c></row>'));
    const sheet = part(written(r.write(r.resolveAll('incoming'))), 'xl/worksheets/sheet1.xml');
    expect(sheet).toContain('<f t="array" ref="A2"></f>');
    expect(sheet).toContain('<f t="dataTable" ref="B2"></f>');
  });

  it('blocks consolidation ranges and reports removed hyperlinks with their location', () => {
    const xml = (rows: string, extra: string): Uint8Array =>
      withSheet(`<worksheet ${NS}><sheetData>${rows}</sheetData>${extra}<pageMargins left="1" right="1" top="1" bottom="1" header="0" footer="0"/></worksheet>`);
    const two = '<row r="1"><c r="A1"><v>1</v></c></row><row r="2"><c r="A2"><v>2</v></c></row>';
    const link = '<hyperlinks><hyperlink ref="A2" location="S!A1"/></hyperlinks>';
    const consolidate = '<dataConsolidate><dataRefs count="1"><dataRef ref="A1:A2" sheet="S"/></dataRefs></dataConsolidate>';
    const r = merge(xml(two, consolidate + link), xml(two, consolidate + link), xml('<row r="1"><c r="A1"><v>1</v></c></row>', consolidate));
    expect(blockers(r.write(r.resolveAll('incoming')))).toEqual(expect.arrayContaining(['hyperlink-removed', 'unsupported-part']));
  });

  it('refreshes pivot caches with a named source when a sheet is rewritten', () => {
    const bytes = (amount: number): Uint8Array =>
      patchZip(
        buildWorkbook({
          sheets: [
            { name: 'Data', sheetId: 1, rows: [['Region', 'Amount'], ['North', amount]] },
            { name: 'Pivot', sheetId: 2, rows: [['T']], pivot: { name: 'P', sourceSheet: 'Data', sourceLastRow: 1, sourceLastCol: 1, rowField: 0, dataField: 1, at: { row: 2, col: 0 } } },
          ],
        }),
        { 'xl/pivotCache/pivotCacheDefinition1.xml': (old) => old.replace(/<worksheetSource [^/]*\/>/, '<worksheetSource name="Src"/>').replace(' refreshOnLoad="1"', '') },
      );
    const r = merge(bytes(1), bytes(1), bytes(2));
    const out = written(writeMergedWorkbook(r.sources, r.resolveAll('incoming'), 'preview'));
    expect(part(out, 'xl/pivotCache/pivotCacheDefinition1.xml')).toContain('refreshOnLoad="1"');
  });
});
