import { strFromU8, unzipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import { CFB_SIGNATURE } from '../../../test/fixtures/generator/cfb';
import { billionLaughsDoctype, buildZipBomb, INVALID_FIXTURES, replaceZipParts, ZIP_BOMB_BYTES } from '../../../test/fixtures/generator/invalid';
import { buildWorkbook } from '../../../test/fixtures/generator/workbook';
import { packageProblems, readCfb } from './readback';

const fixture = (name: string): Uint8Array => {
  const found = INVALID_FIXTURES.find((f) => f.fileName === name);
  if (found === undefined) {
    throw new Error(`No invalid fixture ${name}`);
  }
  return found.build();
};

describe('invalid fixtures', () => {
  it('covers every unsupported input named in the production standards', () => {
    expect(INVALID_FIXTURES.map((f) => f.fileName).sort()).toEqual(
      ['billion-laughs.xlsx', 'binary.xlsb', 'corrupt-truncated.xlsx', 'encrypted.xlsx', 'external-entity.xlsx', 'legacy.xls', 'not-a-zip.xlsx', 'zip-bomb.xlsx'].sort(),
    );
  });

  it('produces a truncated zip and a non-zip that do not unzip', () => {
    expect(() => unzipSync(fixture('corrupt-truncated.xlsx'))).toThrow();
    expect(() => unzipSync(fixture('not-a-zip.xlsx'))).toThrow();
  });

  it('produces compound files for encrypted and legacy workbooks', () => {
    const encrypted = fixture('encrypted.xlsx');
    expect(encrypted.subarray(0, 8)).toEqual(CFB_SIGNATURE);
    expect([...readCfb(encrypted).keys()].sort()).toEqual(['EncryptedPackage', 'EncryptionInfo']);
    const legacy = readCfb(fixture('legacy.xls'));
    expect([...(legacy.get('Workbook') ?? new Uint8Array()).subarray(0, 2)]).toEqual([0x09, 0x08]);
  });

  it('produces an xlsb package with a binary main part', () => {
    const parts = unzipSync(fixture('binary.xlsb'));
    expect(Object.keys(parts)).toContain('xl/workbook.bin');
    expect(strFromU8(parts['[Content_Types].xml'] as Uint8Array)).toContain('sheet.binary.macroEnabled.main');
  });

  it('embeds entity attacks in otherwise valid packages', () => {
    for (const name of ['billion-laughs.xlsx', 'external-entity.xlsx']) {
      const parts = unzipSync(fixture(name));
      expect(strFromU8(parts['xl/worksheets/sheet1.xml'] as Uint8Array)).toContain('<!DOCTYPE worksheet [');
    }
    expect(strFromU8(unzipSync(fixture('external-entity.xlsx'))['xl/worksheets/sheet1.xml'] as Uint8Array)).toContain('SYSTEM "file:///');
    expect(billionLaughsDoctype(3)).toBe('<!DOCTYPE worksheet [\n<!ENTITY lol0 "lol">\n<!ENTITY lol1 "&lol0;&lol0;&lol0;&lol0;&lol0;&lol0;&lol0;&lol0;&lol0;&lol0;">\n<!ENTITY lol2 "&lol1;&lol1;&lol1;&lol1;&lol1;&lol1;&lol1;&lol1;&lol1;&lol1;">\n]>');
  });

  it('builds a zip bomb that inflates far beyond its size', () => {
    const bomb = buildZipBomb(8 * 1024 * 1024);
    expect(packageProblems(bomb)).toEqual([]);
    const sheet = unzipSync(bomb)['xl/worksheets/sheet1.xml'] as Uint8Array;
    expect(sheet.length).toBeGreaterThanOrEqual(8 * 1024 * 1024);
    expect(sheet.length / bomb.length).toBeGreaterThan(100);
    expect(ZIP_BOMB_BYTES).toBe(1024 ** 3);
  });

  it('refuses to replace parts that do not exist', () => {
    const zip = buildWorkbook({ sheets: [{ name: 'A', sheetId: 1, rows: [['x']] }] });
    expect(() => replaceZipParts(zip, { 'xl/missing.xml': '' })).toThrow(/does not exist/);
  });

  it('is detected by the package checker when broken', () => {
    const zip = buildWorkbook({ sheets: [{ name: 'A', sheetId: 1, rows: [['x']] }] });
    const broken = replaceZipParts(zip, {
      'xl/worksheets/sheet1.xml': '<worksheet><sheetData></worksheet>',
      'xl/_rels/workbook.xml.rels':
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId9" Type="x/worksheet" Target="worksheets/gone.xml"/></Relationships>',
    });
    const problems = packageProblems(broken);
    expect(problems.some((p) => p.startsWith('xl/worksheets/sheet1.xml is not well-formed'))).toBe(true);
    expect(problems).toContain('xl/workbook.xml → xl/worksheets/gone.xml (rId9) does not exist');
  });
});
