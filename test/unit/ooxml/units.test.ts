import { unzipSync, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import { detectFileKind, validateWorkbook, type ExpectedSheet } from '../../../src/ooxml';
import { compoundFileStreams } from '../../../src/ooxml/detect';
import { AxisMap } from '../../../src/ooxml/layout';
import { retargetFormula, retargetRef, retargetSqref, type RefResolver } from '../../../src/ooxml/references';
import { Package, relativeTarget, resolveTarget } from '../../../src/ooxml/package';
import { namePattern, removePartTree, renumberVml } from '../../../src/ooxml/parts';
import { SharedStrings, SharedStringWriter } from '../../../src/ooxml/sharedStrings';
import { StyleImporter, Styles } from '../../../src/ooxml/styles';
import { cloneElement, parseXml } from '../../../src/ooxml/xml';
import { buildWorkbook, stylesXml } from '../../fixtures/generator/workbook';

const MAX = 1_048_576;
/** Rows 0–4 kept, 5–6 removed, 7–9 moved down by 1 (one row inserted at 8 in the target). */
const rows = new AxisMap(Int32Array.from([0, 1, 2, 3, 4, -1, -1, 5, 7, 8]), 9, MAX);
const layout = { rows, cols: AxisMap.identity(5, 16_384) };

describe('AxisMap', () => {
  it('maps single indexes, removed ones and positions past the used area', () => {
    expect([rows.index(0), rows.index(5), rows.index(9), rows.index(12)]).toEqual([0, undefined, 8, 11]);
    expect(rows.identity).toBe(false);
    expect(AxisMap.identity(3, MAX).identity).toBe(true);
    expect(rows.monotone).toBe(true);
    expect(new AxisMap(Int32Array.from([1, 0]), 2, MAX).monotone).toBe(false);
    expect(new AxisMap(Int32Array.from([0]), 2, MAX).identity).toBe(false);
    expect(AxisMap.removed(2, MAX).index(1)).toBeUndefined();
    expect(new AxisMap(new Int32Array(0), 0, 10).index(20)).toBeUndefined();
  });

  it('maps ranges with Excel semantics', () => {
    expect(rows.span(1, 3)).toEqual([1, 3]);
    // The end row was removed: the range shrinks.
    expect(rows.span(2, 6)).toEqual([2, 4]);
    // Rows inserted inside the range (target row 6) are included.
    expect(rows.span(4, 8)).toEqual([4, 7]);
    // Entirely removed.
    expect(rows.span(5, 6)).toBeUndefined();
    // Past the used area, and a range that runs into it.
    expect(rows.span(10, 12)).toEqual([9, 11]);
    expect(rows.span(5, 12)).toEqual([5, 11]);
    expect(rows.span(6, 6)).toBeUndefined();
    expect(rows.span(3, 1)).toEqual([1, 3]);
    // Whole-column areas stay whole.
    expect(rows.span(0, MAX - 1)).toEqual([0, MAX - 1]);
    expect(new AxisMap(new Int32Array(0), 0, 10).span(20, 30)).toBeUndefined();
  });
});

describe('re-targeting', () => {
  const resolver = (overrides: Partial<RefResolver> = {}): RefResolver => ({
    sheet: (name) => (name === undefined || name === 'Own' ? { layout, prefix: undefined, present: true } : name === 'Renamed' ? { layout, prefix: "'New Name'", present: true } : name === 'Gone' ? { layout, prefix: undefined, present: false } : undefined),
    keepExternal: true,
    stableLayout: true,
    ...overrides,
  });

  it('rewrites cells, areas, whole rows and columns', () => {
    const out = retargetFormula('A1+$A$9+SUM(A3:B9)+COUNT(9:10)+SUM(C:C)+Own!A8', resolver());
    expect(out).toMatchObject({ text: 'A1+$A$8+SUM(A3:B8)+COUNT(8:9)+SUM(C:C)+Own!A6', changed: true, issues: [] });
    expect(retargetFormula('A1+B2', resolver()).changed).toBe(false);
  });

  it('reports removed cells and sheets instead of writing #REF!', () => {
    expect(retargetFormula('A6*2', resolver()).issues).toEqual(['reference-removed']);
    expect(retargetFormula('SUM(A6:A7)', resolver()).issues).toEqual(['reference-removed']);
    expect(retargetFormula('Gone!A1+Gone!Rate', resolver()).issues).toEqual(['sheet-removed', 'sheet-removed']);
    expect(retargetFormula('Unknown!A1', resolver())).toMatchObject({ text: 'Unknown!A1', issues: [] });
    expect(retargetFormula('A1048576+1', { ...resolver(), sheet: () => ({ layout: { rows: new AxisMap(new Int32Array(0), 5, MAX), cols: layout.cols }, prefix: undefined, present: true }) }).issues).toEqual(['reference-removed']);
  });

  it('renames sheet prefixes, including on names', () => {
    expect(retargetFormula('Renamed!A1+Renamed!Total', resolver()).text).toBe("'New Name'!A1+'New Name'!Total");
    expect(retargetFormula('Own!Total+Total', resolver())).toMatchObject({ changed: false, names: ['Total', 'Total'] });
    expect(retargetFormula('Unknown!Total', resolver()).changed).toBe(false);
  });

  it('keeps external and 3D references only when that is safe', () => {
    expect(retargetFormula('[1]Sheet1!A1+Jan:Mar!A1', resolver()).issues).toEqual([]);
    expect(retargetFormula('[1]Sheet1!A1', resolver({ keepExternal: false })).issues).toEqual(['unsupported-reference']);
    expect(retargetFormula('Jan:Mar!A1', resolver({ stableLayout: false })).issues).toEqual(['unsupported-reference']);
    expect(retargetFormula('Sales[Amount]', resolver()).tables).toEqual(['Sales']);
  });

  it('maps single references and range lists', () => {
    expect(retargetRef('A9', layout)).toEqual({ text: 'A8', changed: true });
    expect(retargetRef('A6', layout)).toEqual({ text: undefined, changed: false });
    expect(retargetRef('Own!A1', layout)).toEqual({ text: 'Own!A1', changed: false });
    expect(retargetSqref('A1 A6:B7  C9', layout)).toEqual({ text: 'A1 C8', changed: true, dropped: 1 });
    expect(retargetSqref('A6', layout)).toEqual({ text: undefined, changed: true, dropped: 1 });
    expect(retargetSqref('A1', layout)).toEqual({ text: 'A1', changed: false, dropped: 0 });
  });
});

describe('package', () => {
  it('resolves and builds relationship targets', () => {
    expect(resolveTarget('xl/worksheets/sheet1.xml', '../drawings/drawing1.xml')).toBe('xl/drawings/drawing1.xml');
    expect(resolveTarget('xl/workbook.xml', '/xl/styles.xml')).toBe('xl/styles.xml');
    expect(resolveTarget('xl/workbook.xml', './my%20sheet.xml')).toBe('xl/my sheet.xml');
    expect(resolveTarget('xl/workbook.xml', 'bad%zz.xml')).toBe('xl/bad%zz.xml');
    expect(relativeTarget('xl/worksheets/sheet1.xml', 'xl/drawings/drawing1.xml')).toBe('../drawings/drawing1.xml');
    expect(relativeTarget('xl/workbook.xml', 'xl/styles.xml')).toBe('styles.xml');
    expect(relativeTarget('', 'xl/workbook.xml')).toBe('xl/workbook.xml');
  });

  it('edits parts, relationships and content types', () => {
    const pkg = Package.open(buildWorkbook({ sheets: [{ name: 'S', sheetId: 1, rows: [['A']], table: { name: 'T', ref: 'A1:A2' } }] }));
    expect(pkg.freeName('xl/worksheets/sheet{n}.xml')).toBe('xl/worksheets/sheet2.xml');
    const id = pkg.addRel('xl/worksheets/sheet1.xml', 'type', 'xl/extra.xml');
    expect(id).toBe('rId2');
    pkg.write('xl/extra.xml', '<x/>', 'application/x-test+xml');
    expect(pkg.contentType('xl/extra.xml')).toBe('application/x-test+xml');
    expect(pkg.changed('xl/extra.xml')).toBe(true);
    expect(removePartTree(pkg, 'xl/worksheets/sheet1.xml').sort()).toEqual(['xl/extra.xml', 'xl/tables/table1.xml', 'xl/worksheets/sheet1.xml']);
    expect(pkg.has('xl/tables/table1.xml')).toBe(false);
    expect(removePartTree(pkg, 'xl/worksheets/sheet1.xml')).toEqual([]);
    expect(() => pkg.read('xl/tables/table1.xml')).toThrow(/missing part/);
    const reopened = Package.open(pkg.toZip());
    expect(reopened.parts()[0]).toBe('[Content_Types].xml');
    expect(reopened.has('xl/tables/table1.xml')).toBe(false);
    expect(reopened.overrides.has('xl/tables/table1.xml')).toBe(false);
    expect(() => Package.open(buildWorkbook({ sheets: [{ name: 'S', sheetId: 1, rows: [] }] }).slice(0, 10))).toThrow();
  });

  it('names copies and renumbers note shapes', () => {
    expect(namePattern('xl/charts/chart3.xml')).toBe('xl/charts/chart{n}.xml');
    expect(namePattern('xl/media/image.png')).toBe('xl/media/image{n}.png');
    expect(namePattern('xl/noext')).toBe('xl/noext{n}');
    const vml = '<xml><o:idmap v:ext="edit" data="1"/><v:shape id="_x0000_s1025" o:spid="_x0000_s1025"/></xml>';
    expect(renumberVml(vml, new Set([2]))).toBe(vml);
    expect(renumberVml(vml, new Set([1, 2]))).toBe('<xml><o:idmap v:ext="edit" data="3"/><v:shape id="_x0000_s3073" o:spid="_x0000_s3073"/></xml>');
  });
});

describe('styles and shared strings', () => {
  it('imports a style that only the source has, reusing identical parts', () => {
    const target = Styles.parse(stylesXml(false), 'styles.xml');
    const source = Styles.parse(stylesXml(true), 'styles.xml');
    const importer = new StyleImporter(target);
    expect(importer.importXf(source, 2)).toBe(2);
    expect(importer.changed).toBe(false);
    const highlight = importer.importXf(source, 6);
    expect(highlight).toBe(6);
    expect(importer.importXf(source, 6)).toBe(6);
    expect(importer.changed).toBe(true);
    expect(target.fingerprint(6)).toBe(source.fingerprint(6));
    expect(target.numFmtCode(164)).toBe('0.0%');
    expect(target.items('fonts')).toHaveLength(4);
    expect(importer.importXf(target, 3)).toBe(3);
    expect(importer.importXf(source, 99)).toBe(0);
    expect(target.fingerprint(99)).toBe('');
    expect(Styles.parse(target.serialize(), 's').fingerprint(6)).toBe(source.fingerprint(6));
  });

  it('adds missing sections in schema order and named styles with their cell style', () => {
    const target = Styles.minimal();
    const source = Styles.parse(
      '<styleSheet xmlns="m"><numFmts count="1"><numFmt numFmtId="170" formatCode="0.000"/></numFmts><fonts count="1"><font><b/></font></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders>' +
        '<cellStyleXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="170" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
        '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="170" fontId="0" fillId="0" borderId="0" xfId="1"><alignment horizontal="center"/></xf></cellXfs>' +
        '<cellStyles count="2"><cellStyle name="Normal" xfId="0" builtinId="0"/><cellStyle name="Precise" xfId="1"/></cellStyles></styleSheet>',
      's',
    );
    const importer = new StyleImporter(target);
    const index = importer.importXf(source, 1);
    expect(target.fingerprint(index)).toBe(source.fingerprint(1));
    expect(target.namedStyles().has('Precise')).toBe(true);
    expect(target.root.children.map((c) => (c.kind === 'element' ? c.name : ''))[0]).toBe('numFmts');
    expect(target.dxf(0)).toBe('');
  });

  it('reads rich text and merges strings without duplicates', () => {
    const sst = SharedStrings.parse('<sst xmlns="m"><si><t>plain</t></si><si><r><t>ri</t></r><r><t>ch</t></r><rPh><t>x</t></rPh></si><extLst/></sst>', 'sst');
    expect([sst.text(0), sst.text(1), sst.text(1), sst.text(5)]).toEqual(['plain', 'rich', 'rich', undefined]);
    const writer = new SharedStringWriter(sst);
    expect(writer.add(parseXml('<si><t>plain</t></si>', 'x'))).toBe(0);
    expect(writer.changed).toBe(false);
    expect(writer.add(parseXml('<si><t>new</t></si>', 'x'))).toBe(2);
    expect(writer.serialize(5)).toBe('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<sst xmlns="m" count="5" uniqueCount="3"><si><t>plain</t></si><si><r><t>ri</t></r><r><t>ch</t></r><rPh><t>x</t></rPh></si><si><t>new</t></si><extLst/></sst>');
    expect(SharedStrings.empty().items).toEqual([]);
  });
});

describe('edge cases', () => {
  it('detects a truncated compound file as a legacy workbook', () => {
    const cfb = new Uint8Array(600);
    cfb.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
    const view = new DataView(cfb.buffer);
    view.setUint16(0x1e, 9, true);
    view.setUint32(0x2c, 1, true);
    view.setUint32(0x4c, 50, true);
    view.setUint32(0x30, 40, true);
    expect(compoundFileStreams(cfb)).toEqual([]);
    expect(detectFileKind(cfb)).toBe('legacy');
  });

  it('renumbers VML drawings that use several shape-id blocks, and leaves others alone', () => {
    const vml = '<xml><o:idmap v:ext="edit" data="1,2"/><v:shape id="_x0000_s2049"/></xml>';
    expect(renumberVml(vml, new Set([2]))).toBe('<xml><o:idmap v:ext="edit" data="1"/><v:shape id="_x0000_s2049"/></xml>');
    expect(renumberVml('<xml/>', new Set([1]))).toBe('<xml/>');
  });

  it('caps the number of reported cell problems and checks part order', () => {
    const bytes = buildWorkbook({ sheets: [{ name: 'S', sheetId: 1, rows: Array.from({ length: 60 }, (_, i) => [i]) }] });
    const wrong: ExpectedSheet[] = [{ name: 'S', cells: new Map(Array.from({ length: 60 }, (_, i) => [`A${i + 1}`, { value: { type: 'number' as const, value: -1 }, formula: undefined, style: '' }])) }];
    expect(validateWorkbook(bytes, wrong)).toHaveLength(51);
    const entries = unzipSync(bytes);
    const reordered = zipSync(Object.fromEntries(Object.entries(entries).reverse()));
    expect(validateWorkbook(reordered, [])).toContain('[Content_Types].xml is not the first part');
  });
});

describe('more re-targeting and parsing details', () => {
  const removedCols = { rows: AxisMap.identity(5, MAX), cols: new AxisMap(Int32Array.from([0, -1, 1]), 2, 16_384) };
  it('maps reversed ranges and reports removed whole rows and columns', () => {
    expect(retargetRef('B9:A1', layout).text).toBe('B8:A1');
    expect(retargetRef('6:7', layout).text).toBeUndefined();
    expect(retargetRef('B:B', removedCols).text).toBeUndefined();
    expect(retargetRef('A:C', removedCols).text).toBe('A:B');
    expect(retargetSqref('', layout)).toEqual({ text: undefined, changed: false, dropped: 0 });
  });

  it('parses rare but valid XML', () => {
    const root = parseXml('<a b = "1" c="&#9;&#xD;&#x10000;"><!--k--><r><t/></r></a>', 'p');
    expect(root.attrs).toEqual([
      ['b', '1'],
      ['c', '\t\r\u{10000}'],
    ]);
    const copy = cloneElement(root);
    expect(copy.children[0]).toEqual({ kind: 'raw', raw: '<!--k-->' });
    expect(SharedStrings.parse('<sst xmlns="m"><si><r><rPr/></r></si></sst>', 's').text(0)).toBe('');
  });
});
