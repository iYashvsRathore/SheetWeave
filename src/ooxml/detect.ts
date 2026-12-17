import { ErrorCodes, ExcelMergeError } from '../shared/errors';

/**
 * Recognises what kind of file a workbook is before parsing it, so unsupported formats get a
 * precise message instead of a generic "corrupt file".
 */
export type FileKind = 'zip' | 'encrypted' | 'legacy' | 'unknown';

const CFB_SIGNATURE = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];

export function detectFileKind(data: Uint8Array): FileKind {
  if (data.length >= 4 && data[0] === 0x50 && data[1] === 0x4b && (data[2] === 3 || data[2] === 5) && (data[3] === 4 || data[3] === 6)) {
    return 'zip';
  }
  if (data.length >= 512 && CFB_SIGNATURE.every((b, i) => data[i] === b)) {
    return compoundFileStreams(data).some((name) => name === 'EncryptedPackage' || name === 'EncryptionInfo') ? 'encrypted' : 'legacy';
  }
  return 'unknown';
}

/**
 * Names of the entries in a compound file's directory. Reads only the directory chain; a
 * malformed file returns whatever was readable (detection then reports it as a legacy workbook).
 */
export function compoundFileStreams(data: Uint8Array): string[] {
  const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
  const shift = view.getUint16(0x1e, true);
  if (shift !== 9 && shift !== 12) {
    return [];
  }
  const sectorSize = 1 << shift;
  const sectorOffset = (id: number): number => (id + 1) * sectorSize;
  const fatSectorCount = view.getUint32(0x2c, true);
  const fat: number[] = [];
  for (let i = 0; i < Math.min(fatSectorCount, 109); i++) {
    const sector = view.getUint32(0x4c + i * 4, true);
    const start = sectorOffset(sector);
    if (start + sectorSize > data.length) {
      break;
    }
    for (let j = 0; j < sectorSize / 4; j++) {
      fat.push(view.getUint32(start + j * 4, true));
    }
  }
  const names: string[] = [];
  const visited = new Set<number>();
  for (let sector = view.getUint32(0x30, true); sector < 0xfffffffa && !visited.has(sector); sector = fat[sector] ?? 0xfffffffe) {
    visited.add(sector);
    const start = sectorOffset(sector);
    if (start + sectorSize > data.length) {
      break;
    }
    for (let entry = start; entry < start + sectorSize; entry += 128) {
      const length = Math.min(view.getUint16(entry + 64, true), 64);
      let name = '';
      for (let k = 0; k + 2 < length; k += 2) {
        name += String.fromCharCode(view.getUint16(entry + k, true));
      }
      if (name !== '') {
        names.push(name);
      }
    }
  }
  return names;
}

/** Throws the matching typed error unless `data` is a zip archive. */
export function assertZipWorkbook(data: Uint8Array): void {
  const kind = detectFileKind(data);
  const options = { filesChanged: false } as const;
  switch (kind) {
    case 'zip':
      return;
    case 'encrypted':
      throw new ExcelMergeError(ErrorCodes.encryptedWorkbook, 'The workbook is password-protected, so its contents cannot be compared.', {
        ...options,
        nextStep: 'Remove the password in Excel (File > Info > Protect Workbook), commit, and try again, or resolve the conflict in Excel.',
      });
    case 'legacy':
      throw new ExcelMergeError(ErrorCodes.legacyWorkbook, 'The file is an Excel 97-2003 workbook (.xls), which is not supported.', {
        ...options,
        nextStep: 'Save the workbook as .xlsx or .xlsm in Excel, or resolve the conflict in Excel.',
      });
    case 'unknown':
      throw new ExcelMergeError(ErrorCodes.notAWorkbook, 'The file is not an Excel workbook.', {
        ...options,
        nextStep: 'Check that the conflicted file is an .xlsx or .xlsm workbook. If it is, restore an intact copy from git.',
      });
  }
}
