import { deflateSync, Inflate } from 'fflate';
import { ErrorCodes, ExcelMergeError, type ErrorCode } from '../shared/errors';

/**
 * Minimal zip container support for OPC packages.
 *
 * Reading parses the central directory and inflates entries on demand while enforcing size limits,
 * so a zip bomb is stopped once it passes the limit instead of after inflating everything. Writing
 * copies the compressed bytes of untouched entries unchanged and deflates only new or replaced
 * entries. ZIP64, encryption and compression methods other than stored and deflate are rejected.
 */

export interface ZipLimits {
  readonly maxEntries: number;
  /** Largest uncompressed size of one entry. */
  readonly maxEntryBytes: number;
  /** Largest uncompressed size of all entries read from one archive. */
  readonly maxTotalBytes: number;
  /** Largest uncompressed/compressed ratio, checked once an entry passes `ratioThresholdBytes`. */
  readonly maxRatio: number;
  readonly ratioThresholdBytes: number;
}

export const DEFAULT_ZIP_LIMITS: ZipLimits = {
  maxEntries: 10_000,
  maxEntryBytes: 512 * 1024 * 1024,
  maxTotalBytes: 768 * 1024 * 1024,
  maxRatio: 400,
  ratioThresholdBytes: 16 * 1024 * 1024,
};

export interface ZipEntry {
  readonly name: string;
  readonly method: number;
  readonly crc: number;
  readonly compressedSize: number;
  readonly size: number;
  readonly dosTime: number;
  readonly dosDate: number;
  /** Offset of the compressed data in the archive. */
  readonly dataOffset: number;
}

function fail(code: ErrorCode, message: string, nextStep: string): never {
  throw new ExcelMergeError(code, message, { filesChanged: false, nextStep });
}

export function corruptWorkbook(detail: string): never {
  fail(ErrorCodes.corruptWorkbook, `The workbook file is damaged (${detail}).`, 'Restore the file from git or ask its author for an intact copy, then try again.');
}

export function workbookTooLarge(detail: string): never {
  fail(ErrorCodes.workbookTooLarge, `The workbook is too large to merge safely (${detail}).`, 'Resolve this conflict in Excel, or reduce the workbook size and try again.');
}

const CRC_TABLE = (() => {
  const table = new Int32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) {
      c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    }
    table[n] = c;
  }
  return table;
})();

export function crc32(data: Uint8Array): number {
  let crc = -1;
  for (let i = 0; i < data.length; i++) {
    crc = (CRC_TABLE[(crc ^ (data[i] as number)) & 0xff] as number) ^ (crc >>> 8);
  }
  return (crc ^ -1) >>> 0;
}

const SIG_LOCAL = 0x04034b50;
const SIG_CENTRAL = 0x02014b50;
const SIG_END = 0x06054b50;
const SIG_ZIP64_LOCATOR = 0x07064b50;

export class ZipArchive {
  readonly entries: readonly ZipEntry[];
  private readonly byName = new Map<string, ZipEntry>();
  private totalRead = 0;

  private constructor(
    private readonly data: Uint8Array,
    entries: ZipEntry[],
    private readonly limits: ZipLimits,
  ) {
    this.entries = entries;
    for (const entry of entries) {
      this.byName.set(entry.name, entry);
    }
  }

  static open(data: Uint8Array, limits: ZipLimits = DEFAULT_ZIP_LIMITS): ZipArchive {
    const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
    const end = findEnd(view);
    if (end >= 20 && view.getUint32(end - 20, true) === SIG_ZIP64_LOCATOR) {
      workbookTooLarge('ZIP64 archives are not supported');
    }
    const count = view.getUint16(end + 10, true);
    const cdSize = view.getUint32(end + 12, true);
    const cdOffset = view.getUint32(end + 16, true);
    if (view.getUint16(end + 4, true) !== 0 || view.getUint16(end + 6, true) !== 0 || view.getUint16(end + 8, true) !== count) {
      corruptWorkbook('multi-disk archive');
    }
    if (count > limits.maxEntries) {
      workbookTooLarge(`${count} entries`);
    }
    if (cdOffset + cdSize > end) {
      corruptWorkbook('central directory out of bounds');
    }
    const decoder = new TextDecoder('utf-8', { fatal: true });
    const entries: ZipEntry[] = [];
    const seen = new Set<string>();
    let p = cdOffset;
    for (let i = 0; i < count; i++) {
      if (p + 46 > end || view.getUint32(p, true) !== SIG_CENTRAL) {
        corruptWorkbook('bad central directory entry');
      }
      const flags = view.getUint16(p + 8, true);
      const method = view.getUint16(p + 10, true);
      const compressedSize = view.getUint32(p + 20, true);
      const size = view.getUint32(p + 24, true);
      const nameLength = view.getUint16(p + 28, true);
      const extraLength = view.getUint16(p + 30, true);
      const commentLength = view.getUint16(p + 32, true);
      const localOffset = view.getUint32(p + 42, true);
      if (p + 46 + nameLength > end) {
        corruptWorkbook('entry name out of bounds');
      }
      let name: string;
      try {
        name = decoder.decode(data.subarray(p + 46, p + 46 + nameLength));
      } catch {
        corruptWorkbook('entry name is not valid UTF-8');
      }
      if ((flags & 1) !== 0) {
        fail(ErrorCodes.encryptedWorkbook, 'The workbook is password-protected.', 'Remove the password in Excel, commit the change, and try again.');
      }
      if (compressedSize === 0xffffffff || size === 0xffffffff || localOffset === 0xffffffff) {
        workbookTooLarge('ZIP64 entries are not supported');
      }
      if (method !== 0 && method !== 8) {
        corruptWorkbook(`unsupported compression method ${method}`);
      }
      const key = name.toLowerCase();
      if (seen.has(key) || name === '' || name.startsWith('/') || name.split('/').includes('..')) {
        corruptWorkbook('duplicate or invalid entry name');
      }
      seen.add(key);
      if (localOffset + 30 > data.length || view.getUint32(localOffset, true) !== SIG_LOCAL) {
        corruptWorkbook('bad local header');
      }
      const dataOffset = localOffset + 30 + view.getUint16(localOffset + 26, true) + view.getUint16(localOffset + 28, true);
      if (dataOffset + compressedSize > data.length) {
        corruptWorkbook('entry data out of bounds');
      }
      if (size > limits.maxEntryBytes) {
        workbookTooLarge('a part exceeds the size limit');
      }
      entries.push({ name, method, crc: view.getUint32(p + 16, true), compressedSize, size, dosTime: view.getUint16(p + 12, true), dosDate: view.getUint16(p + 14, true), dataOffset });
      p += 46 + nameLength + extraLength + commentLength;
    }
    return new ZipArchive(data, entries, limits);
  }

  has(name: string): boolean {
    return this.byName.has(name);
  }

  entry(name: string): ZipEntry | undefined {
    return this.byName.get(name);
  }

  /** The compressed bytes of an entry, for copying it unchanged. */
  raw(entry: ZipEntry): Uint8Array {
    return this.data.subarray(entry.dataOffset, entry.dataOffset + entry.compressedSize);
  }

  /** Inflates an entry, enforcing the limits and verifying its size and checksum. */
  read(name: string): Uint8Array {
    const entry = this.byName.get(name);
    if (entry === undefined) {
      corruptWorkbook(`missing part ${name}`);
    }
    const limits = this.limits;
    const compressed = this.raw(entry);
    let out: Uint8Array;
    if (entry.method === 0) {
      if (entry.compressedSize !== entry.size) {
        corruptWorkbook('stored entry size mismatch');
      }
      this.account(entry.size);
      out = compressed.slice();
    } else {
      const chunks: Uint8Array[] = [];
      let produced = 0;
      let consumed = 0;
      const inflate = new Inflate((chunk) => {
        produced += chunk.length;
        if (produced > entry.size) {
          corruptWorkbook('a part is larger than declared');
        }
        if (produced > limits.ratioThresholdBytes && produced > consumed * limits.maxRatio) {
          workbookTooLarge('compression ratio limit exceeded');
        }
        this.account(chunk.length);
        chunks.push(chunk);
      });
      const step = 256 * 1024;
      try {
        let offset = 0;
        do {
          const piece = compressed.subarray(offset, Math.min(offset + step, compressed.length));
          consumed += piece.length;
          offset += step;
          inflate.push(piece, offset >= compressed.length);
        } while (offset < compressed.length);
      } catch (error: unknown) {
        if (error instanceof ExcelMergeError) {
          throw error;
        }
        corruptWorkbook('compressed data is invalid');
      }
      if (produced !== entry.size) {
        corruptWorkbook('a part is smaller than declared');
      }
      out = new Uint8Array(produced);
      let offset = 0;
      for (const chunk of chunks) {
        out.set(chunk, offset);
        offset += chunk.length;
      }
    }
    if (crc32(out) !== entry.crc) {
      corruptWorkbook('checksum mismatch');
    }
    return out;
  }

  private account(bytes: number): void {
    this.totalRead += bytes;
    if (this.totalRead > this.limits.maxTotalBytes) {
      workbookTooLarge('total uncompressed size limit exceeded');
    }
  }
}

function findEnd(view: DataView): number {
  const min = Math.max(0, view.byteLength - 22 - 0xffff);
  for (let p = view.byteLength - 22; p >= min; p--) {
    if (view.getUint32(p, true) === SIG_END && p + 22 + view.getUint16(p + 20, true) <= view.byteLength) {
      return p;
    }
  }
  corruptWorkbook('end of central directory not found');
}

/** An entry to write: either copied unchanged from an archive, or new content. */
export type ZipWriteEntry =
  | { readonly name: string; readonly copy: ZipEntry; readonly from: ZipArchive }
  | { readonly name: string; readonly data: Uint8Array };

/** 2026-01-01 00:00 in DOS format, used for new entries so output is deterministic. */
const DEFAULT_DOS_DATE = ((2026 - 1980) << 9) | (1 << 5) | 1;

export function writeZip(entries: readonly ZipWriteEntry[]): Uint8Array {
  if (entries.length > 0xffff) {
    workbookTooLarge('too many parts for a zip archive');
  }
  const encoder = new TextEncoder();
  const pieces: Uint8Array[] = [];
  const centrals: Uint8Array[] = [];
  let offset = 0;
  for (const entry of entries) {
    const name = encoder.encode(entry.name);
    let method: number;
    let crc: number;
    let size: number;
    let body: Uint8Array;
    let dosTime = 0;
    let dosDate = DEFAULT_DOS_DATE;
    if ('copy' in entry) {
      ({ method, crc, size, dosTime, dosDate } = entry.copy);
      body = entry.from.raw(entry.copy);
    } else {
      crc = crc32(entry.data);
      size = entry.data.length;
      method = size > 64 ? 8 : 0;
      body = method === 8 ? deflateSync(entry.data, { level: 6 }) : entry.data;
    }
    const utf8 = /[^\x20-\x7e]/.test(entry.name) ? 0x0800 : 0;
    const local = new Uint8Array(30 + name.length);
    const lv = new DataView(local.buffer);
    lv.setUint32(0, SIG_LOCAL, true);
    lv.setUint16(4, 20, true);
    lv.setUint16(6, utf8, true);
    lv.setUint16(8, method, true);
    lv.setUint16(10, dosTime, true);
    lv.setUint16(12, dosDate, true);
    lv.setUint32(14, crc, true);
    lv.setUint32(18, body.length, true);
    lv.setUint32(22, size, true);
    lv.setUint16(26, name.length, true);
    local.set(name, 30);
    const central = new Uint8Array(46 + name.length);
    const cv = new DataView(central.buffer);
    cv.setUint32(0, SIG_CENTRAL, true);
    cv.setUint16(4, 20, true);
    cv.setUint16(6, 20, true);
    cv.setUint16(8, utf8, true);
    cv.setUint16(10, method, true);
    cv.setUint16(12, dosTime, true);
    cv.setUint16(14, dosDate, true);
    cv.setUint32(16, crc, true);
    cv.setUint32(20, body.length, true);
    cv.setUint32(24, size, true);
    cv.setUint16(28, name.length, true);
    cv.setUint32(42, offset, true);
    central.set(name, 46);
    pieces.push(local, body);
    centrals.push(central);
    offset += local.length + body.length;
    if (offset > 0xfffffffe) {
      workbookTooLarge('the merged workbook would exceed 4 GiB');
    }
  }
  const cdSize = centrals.reduce((n, c) => n + c.length, 0);
  const end = new Uint8Array(22);
  const ev = new DataView(end.buffer);
  ev.setUint32(0, SIG_END, true);
  ev.setUint16(8, entries.length, true);
  ev.setUint16(10, entries.length, true);
  ev.setUint32(12, cdSize, true);
  ev.setUint32(16, offset, true);
  const out = new Uint8Array(offset + cdSize + 22);
  let p = 0;
  for (const part of [...pieces, ...centrals, end]) {
    out.set(part, p);
    p += part.length;
  }
  return out;
}
