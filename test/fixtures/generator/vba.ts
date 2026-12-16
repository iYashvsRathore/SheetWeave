import { writeCfb, type CfbEntry } from './cfb';

/**
 * Builds a `vbaProject.bin` per [MS-OVBA] with source code only (no compiled p-code).
 * `_VBA_PROJECT` declares version 0xFFFF, so Office ignores the missing performance cache
 * and compiles the modules from source. Nothing here executes the code.
 */

export interface VbaModuleSpec {
  readonly name: string;
  /** Document modules belong to ThisWorkbook or a worksheet; procedural modules are standard modules. */
  readonly type: 'document' | 'procedural';
  /** Code lines after the `Attribute` header, joined with CRLF on write. */
  readonly code?: readonly string[];
}

export interface VbaProjectSpec {
  readonly projectName?: string;
  /** Deterministic project GUID, uppercase, without braces. */
  readonly projectId?: string;
  readonly modules: readonly VbaModuleSpec[];
}

const WORKBOOK_BASE = '0{00020819-0000-0000-C000-000000000046}';
const WORKSHEET_BASE = '0{00020820-0000-0000-C000-000000000046}';
const CODE_PAGE = 1252;

// ---------------------------------------------------------------------------------------------
// Compression ([MS-OVBA] 2.4.1)
// ---------------------------------------------------------------------------------------------

function copyTokenHelp(difference: number): { lengthMask: number; offsetMask: number; bitCount: number; maximumLength: number } {
  let bitCount = 0;
  while (1 << bitCount < difference) {
    bitCount++;
  }
  bitCount = Math.max(bitCount, 4);
  const lengthMask = 0xffff >> bitCount;
  const offsetMask = ~lengthMask & 0xffff;
  return { lengthMask, offsetMask, bitCount, maximumLength: lengthMask + 3 };
}

export function compressVba(input: Uint8Array): Uint8Array {
  const out: number[] = [0x01];
  for (let chunkStart = 0; chunkStart < input.length; chunkStart += 4096) {
    const chunkEnd = Math.min(chunkStart + 4096, input.length);
    const chunk: number[] = [];
    let current = chunkStart;
    while (current < chunkEnd) {
      const flagIndex = chunk.length;
      chunk.push(0);
      let flags = 0;
      for (let bit = 0; bit < 8 && current < chunkEnd; bit++) {
        let bestLength = 0;
        let bestCandidate = 0;
        for (let candidate = current - 1; candidate >= chunkStart; candidate--) {
          let length = 0;
          while (current + length < chunkEnd && input[candidate + length] === input[current + length]) {
            length++;
          }
          if (length > bestLength) {
            bestLength = length;
            bestCandidate = candidate;
          }
        }
        if (bestLength >= 3) {
          const help = copyTokenHelp(current - chunkStart);
          const length = Math.min(bestLength, help.maximumLength);
          const offset = current - bestCandidate;
          const token = ((offset - 1) << (16 - help.bitCount)) | (length - 3);
          chunk.push(token & 0xff, token >> 8);
          flags |= 1 << bit;
          current += length;
        } else {
          chunk.push(input[current] as number);
          current++;
        }
      }
      chunk[flagIndex] = flags;
    }
    if (chunk.length > 4096) {
      // A raw chunk must hold exactly 4096 bytes; padding would corrupt short source text.
      if (chunkEnd - chunkStart !== 4096) {
        throw new Error('VBA source chunk does not compress; raw chunks need 4096 bytes');
      }
      out.push(0xff, 0x3f);
      for (let i = chunkStart; i < chunkEnd; i++) {
        out.push(input[i] as number);
      }
    } else {
      const header = 0xb000 | (chunk.length + 2 - 3);
      out.push(header & 0xff, header >> 8, ...chunk);
    }
  }
  return Uint8Array.from(out);
}

/** Decompression, used by tests to prove the compressor is lossless. */
export function decompressVba(container: Uint8Array): Uint8Array {
  if (container[0] !== 0x01) {
    throw new Error('Invalid VBA compressed container signature');
  }
  const out: number[] = [];
  let pos = 1;
  while (pos < container.length) {
    const header = (container[pos] as number) | ((container[pos + 1] as number) << 8);
    const size = (header & 0x0fff) + 3;
    if (((header >> 12) & 0x07) !== 0b011) {
      throw new Error('Invalid VBA chunk signature');
    }
    const compressed = (header & 0x8000) !== 0;
    const end = Math.min(pos + size, container.length);
    pos += 2;
    const chunkStart = out.length;
    if (!compressed) {
      for (let i = 0; i < 4096; i++) {
        out.push(container[pos + i] as number);
      }
      pos += 4096;
      continue;
    }
    while (pos < end) {
      const flags = container[pos++] as number;
      for (let bit = 0; bit < 8 && pos < end; bit++) {
        if ((flags & (1 << bit)) === 0) {
          out.push(container[pos++] as number);
        } else {
          const token = (container[pos] as number) | ((container[pos + 1] as number) << 8);
          pos += 2;
          const help = copyTokenHelp(out.length - chunkStart);
          const length = (token & help.lengthMask) + 3;
          const offset = ((token & help.offsetMask) >> (16 - help.bitCount)) + 1;
          const from = out.length - offset;
          for (let i = 0; i < length; i++) {
            out.push(out[from + i] as number);
          }
        }
      }
    }
  }
  return Uint8Array.from(out);
}

// ---------------------------------------------------------------------------------------------
// Record helpers
// ---------------------------------------------------------------------------------------------

class Bytes {
  private readonly data: number[] = [];
  u8(value: number): this {
    this.data.push(value & 0xff);
    return this;
  }
  u16(value: number): this {
    return this.u8(value).u8(value >> 8);
  }
  u32(value: number): this {
    return this.u16(value & 0xffff).u16(value >>> 16);
  }
  raw(bytes: Uint8Array | readonly number[]): this {
    for (const b of bytes) {
      this.data.push(b);
    }
    return this;
  }
  record(id: number, payload: Uint8Array | readonly number[]): this {
    return this.u16(id).u32(payload.length).raw(payload);
  }
  toArray(): Uint8Array {
    return Uint8Array.from(this.data);
  }
}

/** ASCII subset of code page 1252; CR and LF are allowed for line breaks. */
function mbcs(text: string): Uint8Array {
  const bytes = new Uint8Array(text.length);
  for (let i = 0; i < text.length; i++) {
    const code = text.charCodeAt(i);
    if (code > 0x7e || (code < 0x20 && code !== 0x0d && code !== 0x0a)) {
      throw new Error(`Fixture VBA names and code must be printable ASCII: ${JSON.stringify(text)}`);
    }
    bytes[i] = code;
  }
  return bytes;
}

function utf16(text: string): Uint8Array {
  const bytes = new Uint8Array(text.length * 2);
  for (let i = 0; i < text.length; i++) {
    bytes[i * 2] = text.charCodeAt(i) & 0xff;
    bytes[i * 2 + 1] = text.charCodeAt(i) >> 8;
  }
  return bytes;
}

function u32le(value: number): number[] {
  return [value & 0xff, (value >> 8) & 0xff, (value >> 16) & 0xff, (value >>> 24) & 0xff];
}

// ---------------------------------------------------------------------------------------------
// Streams
// ---------------------------------------------------------------------------------------------

export function moduleSource(module: VbaModuleSpec): string {
  const header = [`Attribute VB_Name = "${module.name}"`];
  if (module.type === 'document') {
    header.push(
      `Attribute VB_Base = "${module.name === 'ThisWorkbook' ? WORKBOOK_BASE : WORKSHEET_BASE}"`,
      'Attribute VB_GlobalNameSpace = False',
      'Attribute VB_Creatable = False',
      'Attribute VB_PredeclaredId = True',
      'Attribute VB_Exposed = True',
      'Attribute VB_TemplateDerived = False',
      'Attribute VB_Customizable = True',
    );
  }
  return [...header, ...(module.code ?? [])].join('\r\n') + '\r\n';
}

export function dirStream(projectName: string, modules: readonly VbaModuleSpec[]): Uint8Array {
  const b = new Bytes();
  // PROJECTINFORMATION
  b.record(0x0001, u32le(0x00000001)); // SYSKIND: 32-bit Windows
  b.record(0x0002, u32le(0x00000409)); // LCID
  b.record(0x0014, u32le(0x00000409)); // LCIDINVOKE
  b.u16(0x0003).u32(2).u16(CODE_PAGE); // CODEPAGE
  b.record(0x0004, mbcs(projectName)); // NAME
  b.record(0x0005, []).record(0x0040, []); // DOCSTRING + unicode
  b.record(0x0006, []).record(0x003d, []); // HELPFILEPATH 1 + 2
  b.record(0x0007, u32le(0)); // HELPCONTEXT
  b.record(0x0008, u32le(0)); // LIBFLAGS
  b.u16(0x0009).u32(4).u32(1).u16(0); // VERSION: Reserved=4, major, minor
  b.record(0x000c, []).record(0x003c, []); // CONSTANTS + unicode
  // PROJECTREFERENCES: none. The VBA and Excel libraries are built in.
  // PROJECTMODULES
  b.u16(0x000f).u32(2).u16(modules.length);
  b.u16(0x0013).u32(2).u16(0xffff); // PROJECTCOOKIE
  for (const module of modules) {
    b.record(0x0019, mbcs(module.name));
    b.record(0x0047, utf16(module.name));
    b.record(0x001a, mbcs(module.name)).record(0x0032, utf16(module.name)); // STREAMNAME
    b.record(0x001c, []).record(0x0048, []); // DOCSTRING
    b.record(0x0031, u32le(0)); // OFFSET: source starts at 0, no performance cache
    b.record(0x001e, u32le(0)); // HELPCONTEXT
    b.u16(0x002c).u32(2).u16(0xffff); // COOKIE
    b.u16(module.type === 'procedural' ? 0x0021 : 0x0022).u32(0); // TYPE
    b.u16(0x002b).u32(0); // TERMINATOR
  }
  b.u16(0x0010).u32(0); // dir TERMINATOR
  return b.toArray();
}

/** Data encryption for CMG, DPB and GC values ([MS-OVBA] 2.4.3.2). Returns uppercase hex. */
export function encryptProjectValue(projectId: string, data: Uint8Array, seed: number): string {
  const version = 2;
  let projectKey = 0;
  for (const byte of mbcs(projectId)) {
    projectKey = (projectKey + byte) & 0xff;
  }
  const out: number[] = [seed, seed ^ version, seed ^ projectKey];
  let unencryptedByte1 = projectKey;
  let encryptedByte1 = seed ^ projectKey;
  let encryptedByte2 = seed ^ version;
  const ignoredLength = (seed & 6) / 2;
  const plain = [...Array.from({ length: ignoredLength }, () => 0), ...u32le(data.length), ...data];
  for (const byte of plain) {
    const encrypted = byte ^ ((encryptedByte2 + unencryptedByte1) & 0xff);
    out.push(encrypted);
    encryptedByte2 = encryptedByte1;
    encryptedByte1 = encrypted;
    unencryptedByte1 = byte;
  }
  return out.map((v) => v.toString(16).toUpperCase().padStart(2, '0')).join('');
}

export function projectStream(projectId: string, projectName: string, modules: readonly VbaModuleSpec[]): Uint8Array {
  const id = `{${projectId}}`;
  const lines = [`ID="${id}"`];
  for (const module of modules) {
    lines.push(module.type === 'document' ? `Document=${module.name}/&H00000000` : `Module=${module.name}`);
  }
  lines.push(
    `Name="${projectName}"`,
    'HelpContextID="0"',
    'VersionCompatible32="393222000"',
    `CMG="${encryptProjectValue(id, Uint8Array.of(0, 0, 0, 0), 0x09)}"`,
    `DPB="${encryptProjectValue(id, Uint8Array.of(0), 0x0b)}"`,
    `GC="${encryptProjectValue(id, Uint8Array.of(0xff), 0x0d)}"`,
    '',
    '[Host Extender Info]',
    '&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000',
    '',
    '[Workspace]',
    ...modules.map((m) => `${m.name}=0, 0, 0, 0, C`),
    '',
  );
  return mbcs(lines.join('\r\n'));
}

export function projectWmStream(modules: readonly VbaModuleSpec[]): Uint8Array {
  const b = new Bytes();
  for (const module of modules) {
    b.raw(mbcs(module.name)).u8(0).raw(utf16(module.name)).u16(0);
  }
  return b.u16(0).toArray();
}

export function buildVbaProject(spec: VbaProjectSpec): Uint8Array {
  const projectName = spec.projectName ?? 'VBAProject';
  const projectId = spec.projectId ?? '5A1C6E9B-3F2D-4B7A-9C1E-0D8F2A4B6C10';
  const names = new Set<string>();
  for (const module of spec.modules) {
    if (names.has(module.name.toUpperCase())) {
      throw new Error(`Duplicate VBA module ${module.name}`);
    }
    names.add(module.name.toUpperCase());
  }
  const vbaChildren: CfbEntry[] = [
    // Reserved1 0x61CC, Version 0xFFFF (forces recompilation), Reserved2 0x00, Reserved3.
    { kind: 'stream', name: '_VBA_PROJECT', data: Uint8Array.of(0xcc, 0x61, 0xff, 0xff, 0x00, 0x00, 0x00) },
    { kind: 'stream', name: 'dir', data: compressVba(dirStream(projectName, spec.modules)) },
    ...spec.modules.map(
      (module): CfbEntry => ({ kind: 'stream', name: module.name, data: compressVba(mbcs(moduleSource(module))) }),
    ),
  ];
  return writeCfb([
    { kind: 'storage', name: 'VBA', children: vbaChildren },
    { kind: 'stream', name: 'PROJECT', data: projectStream(projectId, projectName, spec.modules) },
    { kind: 'stream', name: 'PROJECTwm', data: projectWmStream(spec.modules) },
  ]);
}
