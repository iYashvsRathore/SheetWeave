import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import { crc32, writeZip, ZipArchive, type ZipLimits } from '../../../src/ooxml/zip';
import { ExcelMergeError } from '../../../src/shared/errors';

const code = (fn: () => unknown): string => {
  try {
    fn();
  } catch (error: unknown) {
    if (error instanceof ExcelMergeError) {
      return error.code;
    }
    throw error;
  }
  throw new Error('expected an error');
};

const sample = (): Uint8Array =>
  zipSync({ '[Content_Types].xml': strToU8('<Types/>'), 'xl/a.xml': strToU8('x'.repeat(5000)), 'xl/b.bin': [Uint8Array.of(1, 2, 3), { level: 0 }] });

function patch(data: Uint8Array, apply: (view: DataView) => void): Uint8Array {
  const copy = data.slice();
  apply(new DataView(copy.buffer));
  return copy;
}

const endOffset = (data: Uint8Array): number => {
  for (let p = data.length - 22; p >= 0; p--) {
    if (new DataView(data.buffer, data.byteOffset).getUint32(p, true) === 0x06054b50) {
      return p;
    }
  }
  throw new Error('no end record');
};

const centralOffset = (data: Uint8Array): number => new DataView(data.buffer, data.byteOffset).getUint32(endOffset(data) + 16, true);

describe('crc32', () => {
  it('matches the standard check value', () => {
    expect(crc32(strToU8('123456789'))).toBe(0xcbf43926);
    expect(crc32(new Uint8Array())).toBe(0);
  });
});

describe('ZipArchive', () => {
  it('reads stored and deflated entries', () => {
    const zip = ZipArchive.open(sample());
    expect(zip.entries.map((e) => e.name)).toEqual(['[Content_Types].xml', 'xl/a.xml', 'xl/b.bin']);
    expect(new TextDecoder().decode(zip.read('xl/a.xml'))).toBe('x'.repeat(5000));
    expect(zip.read('xl/b.bin')).toEqual(Uint8Array.of(1, 2, 3));
    expect(zip.has('xl/a.xml')).toBe(true);
    expect(zip.entry('missing')).toBeUndefined();
    expect(code(() => zip.read('missing'))).toBe('EMR0201');
  });

  it('round-trips through writeZip, copying untouched entries byte for byte', () => {
    const source = ZipArchive.open(sample());
    const a = source.entry('xl/a.xml');
    if (a === undefined) {
      throw new Error('missing');
    }
    const out = ZipArchive.open(writeZip([{ name: 'xl/a.xml', copy: a, from: source }, { name: 'new/ünï.xml', data: strToU8('<new/>') }, { name: 'big.xml', data: strToU8('y'.repeat(1000)) }]));
    expect(out.raw(out.entry('xl/a.xml') as never)).toEqual(source.raw(a));
    expect(new TextDecoder().decode(out.read('new/ünï.xml'))).toBe('<new/>');
    expect(out.entry('big.xml')?.method).toBe(8);
    expect(out.entry('new/ünï.xml')?.method).toBe(0);
  });

  it('rejects files that are not complete zip archives', () => {
    const data = sample();
    expect(code(() => ZipArchive.open(data.slice(0, 40)))).toBe('EMR0201');
    expect(code(() => ZipArchive.open(new Uint8Array(30)))).toBe('EMR0201');
    const end = endOffset(data);
    expect(code(() => ZipArchive.open(patch(data, (v) => { v.setUint16(end + 4, 1, true); })))).toBe('EMR0201');
    expect(code(() => ZipArchive.open(patch(data, (v) => { v.setUint32(end + 16, end, true); })))).toBe('EMR0201');
    expect(code(() => ZipArchive.open(patch(data, (v) => { v.setUint32(centralOffset(data), 0, true); })))).toBe('EMR0201');
  });

  it('rejects inconsistent entries', () => {
    const data = sample();
    const cd = centralOffset(data);
    const local = (view: DataView): number => view.getUint32(cd + 42, true);
    expect(code(() => ZipArchive.open(patch(data, (v) => { v.setUint16(cd + 10, 12, true); })))).toBe('EMR0201');
    expect(code(() => ZipArchive.open(patch(data, (v) => { v.setUint16(cd + 8, 1, true); })))).toBe('EMR0202');
    expect(code(() => ZipArchive.open(patch(data, (v) => { v.setUint32(cd + 20, 0xffffffff, true); })))).toBe('EMR0205');
    expect(code(() => ZipArchive.open(patch(data, (v) => { v.setUint32(local(v), 0, true); })))).toBe('EMR0201');
    expect(code(() => ZipArchive.open(patch(data, (v) => { v.setUint32(cd + 20, data.length, true); })))).toBe('EMR0201');
    expect(code(() => ZipArchive.open(patch(data, (v) => { v.setUint16(cd + 28, 0xffff, true); })))).toBe('EMR0201');
    const badName = patch(data, (v) => {
      v.setUint8(cd + 46, 0xff);
    });
    expect(code(() => ZipArchive.open(badName))).toBe('EMR0201');
  });

  it('rejects duplicate, absolute and parent-directory entry names', () => {
    for (const names of [['a.xml', 'A.XML'], ['/a.xml'], ['x/../a.xml']]) {
      const zip = writeZip(names.map((name) => ({ name, data: strToU8('1') })));
      expect(code(() => ZipArchive.open(zip))).toBe('EMR0201');
    }
  });

  it('rejects ZIP64 archives', () => {
    const data = sample();
    const end = endOffset(data);
    const withLocator = new Uint8Array(data.length + 20);
    withLocator.set(data.subarray(0, end), 0);
    new DataView(withLocator.buffer).setUint32(end, 0x07064b50, true);
    withLocator.set(data.subarray(end), end + 20);
    expect(code(() => ZipArchive.open(withLocator))).toBe('EMR0205');
  });

  it('detects damaged data, sizes and checksums', () => {
    const data = sample();
    const zip = ZipArchive.open(data);
    const a = zip.entry('xl/a.xml') as { dataOffset: number };
    const b = zip.entry('xl/b.bin') as { dataOffset: number };
    const cd = centralOffset(data);
    const second = cd + 46 + '[Content_Types].xml'.length;
    expect(code(() => ZipArchive.open(patch(data, (v) => { v.setUint32(second + 16, 1, true); })).read('xl/a.xml'))).toBe('EMR0201');
    expect(code(() => ZipArchive.open(patch(data, (v) => { v.setUint32(second + 24, 10, true); })).read('xl/a.xml'))).toBe('EMR0201');
    expect(code(() => ZipArchive.open(patch(data, (v) => { v.setUint32(second + 24, 6000, true); })).read('xl/a.xml'))).toBe('EMR0201');
    expect(code(() => ZipArchive.open(patch(data, (v) => { v.setUint32(a.dataOffset, 0xffffffff, true); })).read('xl/a.xml'))).toBe('EMR0201');
    const third = second + 46 + 'xl/a.xml'.length;
    expect(code(() => ZipArchive.open(patch(data, (v) => { v.setUint32(third + 24, 4, true); })).read('xl/b.bin'))).toBe('EMR0201');
    expect(b.dataOffset).toBeGreaterThan(0);
  });

  it('enforces entry, size, total and ratio limits while inflating', () => {
    const base: ZipLimits = { maxEntries: 10, maxEntryBytes: 1 << 20, maxTotalBytes: 1 << 20, maxRatio: 400, ratioThresholdBytes: 1 << 20 };
    expect(code(() => ZipArchive.open(sample(), { ...base, maxEntries: 2 }))).toBe('EMR0205');
    expect(code(() => ZipArchive.open(sample(), { ...base, maxEntryBytes: 100 }))).toBe('EMR0205');
    const total = ZipArchive.open(sample(), { ...base, maxTotalBytes: 6000 });
    total.read('xl/a.xml');
    expect(code(() => total.read('xl/a.xml'))).toBe('EMR0205');
    expect(code(() => ZipArchive.open(sample(), { ...base, maxTotalBytes: 2 }).read('xl/b.bin'))).toBe('EMR0205');
    expect(code(() => ZipArchive.open(sample(), { ...base, maxRatio: 2, ratioThresholdBytes: 100 }).read('xl/a.xml'))).toBe('EMR0205');
  });
});
