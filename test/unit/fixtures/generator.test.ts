import { describe, expect, it } from 'vitest';
import { compareCfbNames, CFB_SIGNATURE, writeCfb } from '../../../test/fixtures/generator/cfb';
import { relsPartName } from '../../../test/fixtures/generator/package';
import { buildVbaProject, compressVba, decompressVba, dirStream, encryptProjectValue, moduleSource, projectWmStream } from '../../../test/fixtures/generator/vba';
import { absoluteRange, attrs, cellRef, columnLetters, escapeXml, quoteSheetName } from '../../../test/fixtures/generator/xml';
import { readCfb } from './readback';

const hex = (bytes: Uint8Array): string => Array.from(bytes, (b) => b.toString(16).padStart(2, '0')).join(' ');
const ascii = (text: string): Uint8Array => Uint8Array.from(text, (c) => c.charCodeAt(0));

describe('xml helpers', () => {
  it('converts column indices to letters', () => {
    expect([0, 25, 26, 51, 52, 701, 702, 16383].map(columnLetters)).toEqual(['A', 'Z', 'AA', 'AZ', 'BA', 'ZZ', 'AAA', 'XFD']);
    expect(() => columnLetters(-1)).toThrow(RangeError);
    expect(cellRef(0, 0)).toBe('A1');
    expect(cellRef(99, 2)).toBe('C100');
  });

  it('escapes markup and quotes sheet names only when needed', () => {
    expect(escapeXml(`<a href="x">Tom & 'Jo'</a>`)).toBe('&lt;a href=&quot;x&quot;&gt;Tom &amp; &apos;Jo&apos;&lt;/a&gt;');
    expect(attrs({ a: 1, b: undefined, c: true, d: false, e: 'x&y' })).toBe(' a="1" c="1" d="0" e="x&amp;y"');
    expect(quoteSheetName('Orders')).toBe('Orders');
    expect(quoteSheetName("Q3 Final's")).toBe("'Q3 Final''s'");
    expect(absoluteRange('Q3 Final', 0, 0, 9, 1)).toBe("'Q3 Final'!$A$1:$B$10");
  });

  it('names relationship parts', () => {
    expect(relsPartName('')).toBe('_rels/.rels');
    expect(relsPartName('xl/workbook.xml')).toBe('xl/_rels/workbook.xml.rels');
    expect(relsPartName('xl/worksheets/sheet1.xml')).toBe('xl/worksheets/_rels/sheet1.xml.rels');
  });
});

describe('compound file writer', () => {
  it('round-trips mini and regular streams through an independent reader', () => {
    const big = Uint8Array.from({ length: 10_000 }, (_, i) => (i * 7) & 0xff);
    const small = ascii('hello');
    const file = writeCfb([
      { kind: 'storage', name: 'Store', children: [{ kind: 'stream', name: 'Inner', data: small }, { kind: 'stream', name: 'A', data: Uint8Array.of(1) }] },
      { kind: 'stream', name: 'Big', data: big },
      { kind: 'stream', name: 'Empty', data: new Uint8Array() },
    ]);
    expect(file.subarray(0, 8)).toEqual(CFB_SIGNATURE);
    expect(file.length % 512).toBe(0);
    const streams = readCfb(file);
    expect([...streams.keys()].sort()).toEqual(['Big', 'Empty', 'Store/A', 'Store/Inner']);
    expect(streams.get('Big')).toEqual(big);
    expect(streams.get('Store/Inner')).toEqual(small);
    expect(streams.get('Empty')).toEqual(new Uint8Array());
  });

  it('orders siblings by length, then case-insensitively', () => {
    expect(['dir', 'PROJECTwm', 'VBA', 'PROJECT', '_VBA_PROJECT', 'ThisWorkbook'].sort(compareCfbNames)).toEqual(['dir', 'VBA', 'PROJECT', 'PROJECTwm', 'ThisWorkbook', '_VBA_PROJECT']);
    expect(compareCfbNames('abc', 'ABC')).toBe(0);
  });

  it('rejects invalid and duplicate names', () => {
    expect(() => writeCfb([{ kind: 'stream', name: 'a/b', data: Uint8Array.of(1) }])).toThrow(/Invalid CFB entry name/);
    expect(() => writeCfb([{ kind: 'stream', name: 'x'.repeat(32), data: Uint8Array.of(1) }])).toThrow(/Invalid CFB entry name/);
    expect(() =>
      writeCfb([
        { kind: 'stream', name: 'Same', data: Uint8Array.of(1) },
        { kind: 'stream', name: 'SAME', data: Uint8Array.of(2) },
      ]),
    ).toThrow(/Duplicate/);
  });
});

describe('MS-OVBA compression', () => {
  // Examples from [MS-OVBA] section 3.2 (revision 15.0), byte for byte.
  it('matches the specification example with no compression', () => {
    expect(hex(compressVba(ascii('abcdefghijklmnopqrstuv.')))).toBe(
      '01 19 b0 00 61 62 63 64 65 66 67 68 00 69 6a 6b 6c 6d 6e 6f 70 00 71 72 73 74 75 76 2e',
    );
  });

  it('matches the specification example with copy tokens', () => {
    expect(hex(compressVba(ascii('#aaabcdefaaaaghijaaaaaklaaamnopqaaaaaaaaaaaarstuvwxyzaaa')))).toBe(
      '01 2f b0 00 23 61 61 61 62 63 64 65 82 66 00 70 61 67 68 69 6a 01 38 08 61 6b 6c 00 20 6d 6e 6f 70 06 71 02 70 04 00 72 73 74 75 76 10 77 78 79 7a 00 2c',
    );
  });

  it('round-trips multi-chunk repetitive and incompressible input', () => {
    const repetitive = ascii('Attribute VB_Name = "Module1"\r\n'.repeat(400));
    expect(decompressVba(compressVba(repetitive))).toEqual(repetitive);
    let seed = 1;
    const noisy = Uint8Array.from({ length: 4096 * 2 }, () => {
      seed = (seed * 1103515245 + 12345) & 0x7fffffff;
      return 0x20 + ((seed >>> 16) % 90);
    });
    const compressed = compressVba(noisy);
    expect(decompressVba(compressed)).toEqual(noisy);
    // Incompressible full chunks are stored raw (header 0x3FFF, flag clear).
    expect(compressed[1]).toBe(0xff);
    expect(compressed[2]).toBe(0x3f);
    expect(compressVba(new Uint8Array())).toEqual(Uint8Array.of(1));
  });

  it('refuses a short chunk that cannot be stored compressed', () => {
    let seed = 7;
    const noisy = Uint8Array.from({ length: 4000 }, () => {
      seed = (seed * 1103515245 + 12345) & 0x7fffffff;
      return (seed >>> 16) & 0xff;
    });
    expect(() => compressVba(noisy)).toThrow(/does not compress/);
  });

  it('rejects malformed containers', () => {
    expect(() => decompressVba(Uint8Array.of(2))).toThrow(/signature/);
    expect(() => decompressVba(Uint8Array.of(1, 0x00, 0x00))).toThrow(/chunk signature/);
  });
});

/** Inverse of encryptProjectValue per [MS-OVBA] 2.4.3.3, implemented separately. */
function decryptProjectValue(hexText: string): { version: number; projectKey: number; data: number[] } {
  const bytes = hexText.match(/../g)?.map((h) => parseInt(h, 16)) ?? [];
  const seed = bytes[0] as number;
  const versionEnc = bytes[1] as number;
  const projectKeyEnc = bytes[2] as number;
  let unencrypted1 = seed ^ projectKeyEnc;
  let encrypted1 = projectKeyEnc;
  let encrypted2 = versionEnc;
  let pos = 3;
  const next = (): number => {
    const enc = bytes[pos++] as number;
    const plain = enc ^ ((encrypted2 + unencrypted1) & 0xff);
    encrypted2 = encrypted1;
    encrypted1 = enc;
    unencrypted1 = plain;
    return plain;
  };
  for (let i = 0; i < (seed & 6) / 2; i++) {
    next();
  }
  const length = next() | (next() << 8) | (next() << 16) | (next() << 24);
  const data = Array.from({ length }, next);
  return { version: seed ^ versionEnc, projectKey: seed ^ projectKeyEnc, data };
}

describe('VBA project', () => {
  it('encrypts protection values so they decrypt to the input', () => {
    for (const seed of [0x00, 0x02, 0x07, 0x0b]) {
      const decrypted = decryptProjectValue(encryptProjectValue('{ABC}', Uint8Array.of(0, 0, 0, 0), seed));
      expect(decrypted.version).toBe(2);
      expect(decrypted.projectKey).toBe(('{ABC}'.split('').reduce((s, c) => s + c.charCodeAt(0), 0)) & 0xff);
      expect(decrypted.data).toEqual([0, 0, 0, 0]);
    }
  });

  it('writes document and procedural module headers', () => {
    expect(moduleSource({ name: 'Module1', type: 'procedural', code: ['Sub A()', 'End Sub'] })).toBe('Attribute VB_Name = "Module1"\r\nSub A()\r\nEnd Sub\r\n');
    const doc = moduleSource({ name: 'ThisWorkbook', type: 'document' });
    expect(doc).toContain('Attribute VB_Base = "0{00020819-0000-0000-C000-000000000046}"');
    expect(moduleSource({ name: 'Sheet1', type: 'document' })).toContain('00020820');
  });

  it('builds a compound file with the required streams', () => {
    const modules = [
      { name: 'ThisWorkbook', type: 'document' as const },
      { name: 'Module1', type: 'procedural' as const, code: ['Option Explicit'] },
    ];
    const streams = readCfb(buildVbaProject({ modules }));
    expect([...streams.keys()].sort()).toEqual(['PROJECT', 'PROJECTwm', 'VBA/Module1', 'VBA/ThisWorkbook', 'VBA/_VBA_PROJECT', 'VBA/dir']);
    expect(hex(streams.get('VBA/_VBA_PROJECT') ?? new Uint8Array())).toBe('cc 61 ff ff 00 00 00');
    expect(decompressVba(streams.get('VBA/dir') ?? new Uint8Array())).toEqual(dirStream('VBAProject', modules));
    expect(new TextDecoder().decode(decompressVba(streams.get('VBA/Module1') ?? new Uint8Array()))).toBe('Attribute VB_Name = "Module1"\r\nOption Explicit\r\n');
    const project = new TextDecoder().decode(streams.get('PROJECT'));
    expect(project).toMatch(/^ID="\{[0-9A-F-]{36}\}"\r\nDocument=ThisWorkbook\/&H00000000\r\nModule=Module1\r\n/);
    expect(project).toMatch(/CMG="[0-9A-F]+"\r\nDPB="[0-9A-F]+"\r\nGC="[0-9A-F]+"/);
    expect(streams.get('PROJECTwm')).toEqual(projectWmStream(modules));
  });

  it('rejects duplicate modules and non-ASCII text', () => {
    expect(() => buildVbaProject({ modules: [{ name: 'A', type: 'procedural' }, { name: 'a', type: 'procedural' }] })).toThrow(/Duplicate/);
    expect(() => buildVbaProject({ modules: [{ name: 'Modulé', type: 'procedural' }] })).toThrow(/printable ASCII/);
  });
});
