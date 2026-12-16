import { strToU8, unzipSync, Zip, ZipDeflate, zipSync, type Zippable } from 'fflate';
import { writeCfb } from './cfb';
import { PackageBuilder } from './package';
import { buildWorkbook, type WorkbookSpec } from './workbook';

/**
 * Inputs the extension must reject safely: each one exercises a failure path from the
 * production standards (corrupt zip, encryption, unsupported formats, resource exhaustion,
 * XML entity attacks).
 */
export interface InvalidFixture {
  readonly fileName: string;
  readonly description: string;
  build(): Uint8Array;
}

const FIXED_MTIME = new Date(2026, 0, 1, 0, 0, 0);

const simple: WorkbookSpec = {
  sheets: [{ name: 'Sheet1', sheetId: 1, rows: [['Name', 'Value'], ['alpha', 1], ['beta', 2]] }],
};

/** Rewrites parts of an existing zip, keeping entry order. */
export function replaceZipParts(zip: Uint8Array, replacements: Record<string, string | Uint8Array>): Uint8Array {
  const entries = unzipSync(zip);
  const out: Zippable = {};
  for (const [name, data] of Object.entries(entries)) {
    const replacement = replacements[name];
    const bytes = replacement === undefined ? data : typeof replacement === 'string' ? strToU8(replacement) : replacement;
    out[name] = [bytes, { mtime: FIXED_MTIME, level: 6 }];
  }
  for (const name of Object.keys(replacements)) {
    if (!(name in entries)) {
      throw new Error(`Part ${name} does not exist in the source zip`);
    }
  }
  return zipSync(out);
}

const sheetWithDoctype = (doctype: string, text: string): string =>
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
  `${doctype}\n` +
  '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
  `<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>${text}</t></is></c></row></sheetData></worksheet>`;

export function billionLaughsDoctype(levels = 10): string {
  let doctype = '<!DOCTYPE worksheet [\n<!ENTITY lol0 "lol">\n';
  for (let i = 1; i < levels; i++) {
    doctype += `<!ENTITY lol${i} "${`&lol${i - 1};`.repeat(10)}">\n`;
  }
  return `${doctype}]>`;
}

/**
 * A structurally valid workbook whose single worksheet part inflates to `uncompressedBytes`
 * (rounded up to whole rows). Built with streaming deflate so memory stays small.
 */
export function buildZipBomb(uncompressedBytes: number): Uint8Array {
  const pkg = new PackageBuilder();
  const SML = 'application/vnd.openxmlformats-officedocument.spreadsheetml';
  pkg.addPart(
    'xl/workbook.xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>',
    `${SML}.sheet.main+xml`,
  );
  pkg.relate('', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument', 'xl/workbook.xml');
  pkg.relate('xl/workbook.xml', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet', 'worksheets/sheet1.xml');
  // Declare the content type; the part itself is streamed in below.
  const skeleton = unzipSync(pkg.toZip());
  const contentTypes = new TextDecoder()
    .decode(skeleton['[Content_Types].xml'])
    .replace('</Types>', `<Override PartName="/xl/worksheets/sheet1.xml" ContentType="${SML}.worksheet+xml"/></Types>`);

  const chunks: Uint8Array[] = [];
  const state = { finished: false };
  const zip = new Zip((error, data, final) => {
    if (error !== null) {
      throw error;
    }
    chunks.push(data);
    state.finished = final;
  });
  const addWhole = (name: string, data: Uint8Array): void => {
    const file = new ZipDeflate(name, { level: 6 });
    file.mtime = FIXED_MTIME;
    zip.add(file);
    file.push(data, true);
  };
  addWhole('[Content_Types].xml', strToU8(contentTypes));
  for (const [name, data] of Object.entries(skeleton)) {
    if (name !== '[Content_Types].xml') {
      addWhole(name, data);
    }
  }

  const sheet = new ZipDeflate('xl/worksheets/sheet1.xml', { level: 1 });
  sheet.mtime = FIXED_MTIME;
  zip.add(sheet);
  const head = strToU8('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>');
  const tail = strToU8('</sheetData></worksheet>');
  sheet.push(head);
  const row = '<row><c><v>0</v></c></row>';
  const block = strToU8(row.repeat(Math.ceil((1024 * 1024) / row.length)));
  let written = head.length + tail.length;
  while (written < uncompressedBytes) {
    sheet.push(block);
    written += block.length;
  }
  sheet.push(tail, true);
  zip.end();
  if (!state.finished) {
    throw new Error('Streaming zip did not complete synchronously');
  }
  const total = chunks.reduce((n, c) => n + c.length, 0);
  const out = new Uint8Array(total);
  let offset = 0;
  for (const chunk of chunks) {
    out.set(chunk, offset);
    offset += chunk.length;
  }
  return out;
}

/** Default inflated size of zip-bomb.xlsx on disk. */
export const ZIP_BOMB_BYTES = 1024 * 1024 * 1024;

export const INVALID_FIXTURES: readonly InvalidFixture[] = [
  {
    fileName: 'corrupt-truncated.xlsx',
    description: 'A valid workbook cut off at 60% of its length; the zip central directory is missing.',
    build: (): Uint8Array => {
      const zip = buildWorkbook(simple);
      return zip.slice(0, Math.floor(zip.length * 0.6));
    },
  },
  {
    fileName: 'not-a-zip.xlsx',
    description: 'Plain text saved with an .xlsx extension.',
    build: (): Uint8Array => strToU8('This file is not a workbook.\n'),
  },
  {
    fileName: 'encrypted.xlsx',
    description:
      'Password-protected workbook layout: a compound file with EncryptionInfo and EncryptedPackage streams instead of a zip. Detection only; the payload is not real ciphertext.',
    build: (): Uint8Array => {
      const info = new Uint8Array([0x04, 0x00, 0x04, 0x00, 0x40, 0x00, 0x00, 0x00, ...strToU8('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<encryption xmlns="http://schemas.microsoft.com/office/2006/encryption"/>')]);
      const payload = new Uint8Array(4104);
      new DataView(payload.buffer).setUint32(0, 4096, true);
      for (let i = 8; i < payload.length; i++) {
        payload[i] = (i * 31 + 7) & 0xff;
      }
      return writeCfb([
        { kind: 'stream', name: 'EncryptionInfo', data: info },
        { kind: 'stream', name: 'EncryptedPackage', data: payload },
      ]);
    },
  },
  {
    fileName: 'legacy.xls',
    description: 'Excel 97-2003 layout: a compound file with a Workbook stream starting with a BIFF8 BOF record. Detection only.',
    build: (): Uint8Array => {
      const stream = new Uint8Array(512);
      stream.set([0x09, 0x08, 0x10, 0x00, 0x00, 0x06, 0x05, 0x00], 0);
      return writeCfb([{ kind: 'stream', name: 'Workbook', data: stream }]);
    },
  },
  {
    fileName: 'binary.xlsb',
    description: 'Excel binary workbook layout: a zip whose main part is xl/workbook.bin. Detection only.',
    build: (): Uint8Array => {
      const pkg = new PackageBuilder();
      pkg.addPart('xl/workbook.bin', Uint8Array.of(0x83, 0x01, 0x00), 'application/vnd.ms-excel.sheet.binary.macroEnabled.main');
      pkg.relate('', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument', 'xl/workbook.bin');
      return pkg.toZip();
    },
  },
  {
    fileName: 'billion-laughs.xlsx',
    description: 'Worksheet XML with nested internal entities that expand to 10^9 characters if entity expansion is enabled.',
    build: (): Uint8Array => replaceZipParts(buildWorkbook(simple), { 'xl/worksheets/sheet1.xml': sheetWithDoctype(billionLaughsDoctype(), '&lol9;') }),
  },
  {
    fileName: 'external-entity.xlsx',
    description: 'Worksheet XML with an external entity pointing at a local file (XXE). It must never be resolved.',
    build: (): Uint8Array =>
      replaceZipParts(buildWorkbook(simple), {
        'xl/worksheets/sheet1.xml': sheetWithDoctype('<!DOCTYPE worksheet [<!ENTITY xxe SYSTEM "file:///C:/Windows/win.ini">]>', '&xxe;'),
      }),
  },
  {
    fileName: 'zip-bomb.xlsx',
    description: `A workbook whose worksheet inflates to ${ZIP_BOMB_BYTES / 1024 / 1024} MiB from about 1 MiB on disk.`,
    build: (): Uint8Array => buildZipBomb(ZIP_BOMB_BYTES),
  },
];
