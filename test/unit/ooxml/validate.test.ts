import { describe, expect, it } from 'vitest';
import { validateWorkbook, type ExpectedSheet } from '../../../src/ooxml';
import { buildScenarioFiles, scenarioById } from '../../fixtures/generator/index';
import { merge, patchZip, written } from './mergeHelpers';

const files = buildScenarioFiles(scenarioById('three-sheets'));
const m = merge(files.base, files.current as Uint8Array, files.incoming);
const out = m.write(m.resolveAll('incoming'));
const bytes = written(out);
const expected = out.ok ? out.expected : [];

describe('validateWorkbook', () => {
  it('accepts the written merge', () => {
    expect(validateWorkbook(bytes, expected)).toEqual([]);
  });

  it('reports a file that cannot be read back', () => {
    expect(validateWorkbook(bytes.slice(0, 100), expected)[0]).toMatch(/cannot be read back/);
  });

  it('reports package problems', () => {
    const broken = patchZip(bytes, {
      'xl/extra.bin': new Uint8Array([1]),
      'xl/broken.xml': '<a>',
      'xl/_rels/workbook.xml.rels': (old) => old.replace('</Relationships>', '<Relationship Id="rId99" Type="t" Target="missing.xml"/><Relationship Id="rId98" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain" Target="extra.bin"/></Relationships>'),
      '[Content_Types].xml': (old) => old.replace('</Types>', '<Override PartName="/xl/gone.xml" ContentType="x"/><Override PartName="/xl/broken.xml" ContentType="application/xml"/></Types>'),
    });
    expect(validateWorkbook(broken, expected)).toEqual(
      expect.arrayContaining([
        'xl/extra.bin has no content type',
        'xl/broken.xml is not well-formed XML',
        'content type declared for missing part xl/gone.xml',
        'xl/workbook.xml refers to missing part xl/missing.xml',
        'calcChain.xml is still referenced',
      ]),
    );
  });

  it('reports cells, sheets and counts that differ from the merge result', () => {
    const changed: ExpectedSheet[] = expected.map((sheet, i) => {
      const cells = new Map(sheet.cells);
      if (i === 0) {
        cells.set('A2', { value: { type: 'string', value: 'different' }, formula: undefined, style: '' });
        cells.delete('B2');
        cells.set('Z99', { value: { type: 'blank' }, formula: undefined, style: '' });
      }
      return { name: i === 2 ? 'Renamed' : sheet.name, cells };
    });
    expect(validateWorkbook(bytes, changed)).toEqual(['the sheets are not the expected ones', 'Orders!A2 differs from the merge result', 'Orders!B2 is unexpected']);
    const missing = expected.map((sheet, i) => ({ name: sheet.name, cells: i === 0 ? new Map([...sheet.cells, ['Z99', { value: { type: 'blank' as const }, formula: undefined, style: '' }]]) : sheet.cells }));
    expect(validateWorkbook(bytes, missing)).toEqual([`Orders has ${expected[0]?.cells.size ?? 0} cells instead of ${(expected[0]?.cells.size ?? 0) + 1}`]);
  });
});
