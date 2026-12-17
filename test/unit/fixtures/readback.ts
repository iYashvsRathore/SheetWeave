import { strFromU8, unzipSync } from 'fflate';
import { XMLParser } from 'fast-xml-parser';
import { SyntaxValidator } from 'fast-xml-validator';

/**
 * Independent readers used to check generated fixtures: they re-parse the zip and XML with a
 * third-party parser instead of trusting the writer's own data structures.
 */

export interface XmlElement {
  readonly [key: string]: unknown;
}

const parser = new XMLParser({
  ignoreAttributes: false,
  attributeNamePrefix: '@_',
  parseTagValue: false,
  parseAttributeValue: false,
  trimValues: false,
  alwaysCreateTextNode: true,
  isArray: (_name, _path, _leaf, isAttribute) => !isAttribute,
});

export function parseXml(xml: string): XmlElement {
  // XMLParser.parse is typed `any`; narrow to unknown and check the shape before use.
  const result: unknown = parser.parse(xml);
  if (typeof result !== 'object' || result === null) {
    throw new Error('XML did not parse to an object');
  }
  return result as XmlElement;
}

export function children(node: XmlElement, name: string): XmlElement[] {
  const value = node[name];
  return Array.isArray(value) ? (value as XmlElement[]) : [];
}

export function child(node: XmlElement, name: string): XmlElement {
  const found = children(node, name)[0];
  if (found === undefined) {
    throw new Error(`Missing element <${name}>`);
  }
  return found;
}

export function attr(node: XmlElement, name: string): string | undefined {
  const value = node[`@_${name}`];
  return typeof value === 'string' ? value : undefined;
}

export function text(node: XmlElement): string {
  const value = node['#text'];
  if (typeof value === 'string') {
    return value;
  }
  if (Array.isArray(value)) {
    return value.map((v) => (typeof v === 'string' ? v : '')).join('');
  }
  return '';
}

export type ReadValue = string | number | boolean | null;

export interface ReadSheet {
  readonly name: string;
  readonly sheetId: number;
  readonly part: string;
  /** Dense values; row 0 is Excel row 1. */
  readonly rows: ReadValue[][];
  /** A1 reference → formula text, or `shared:<si>` for shared formula followers. */
  readonly formulas: Map<string, string>;
  /** Shared formula index → A1 reference of the cell that holds its text. */
  readonly sharedMasters: Map<string, string>;
}

export interface ReadWorkbook {
  readonly parts: Readonly<Record<string, Uint8Array>>;
  readonly sheets: readonly ReadSheet[];
  xml(part: string): XmlElement;
}

export function decodeRef(ref: string): { row: number; col: number } {
  const match = /^([A-Z]+)(\d+)$/.exec(ref);
  if (match === null) {
    throw new Error(`Bad cell reference ${ref}`);
  }
  let col = 0;
  for (const ch of match[1] as string) {
    col = col * 26 + ch.charCodeAt(0) - 64;
  }
  return { row: Number(match[2]) - 1, col: col - 1 };
}

export function resolveTarget(sourcePart: string, target: string): string {
  if (target.startsWith('/')) {
    return target.slice(1);
  }
  const segments = sourcePart.split('/').slice(0, -1);
  for (const segment of target.split('/')) {
    if (segment === '..') {
      segments.pop();
    } else if (segment !== '.') {
      segments.push(segment);
    }
  }
  return segments.join('/');
}

export function relsPartFor(part: string): string {
  const slash = part.lastIndexOf('/');
  return `${part.slice(0, slash + 1)}_rels/${part.slice(slash + 1)}.rels`;
}

export function relationships(parts: Readonly<Record<string, Uint8Array>>, source: string): { id: string; type: string; target: string }[] {
  const relsName = source === '' ? '_rels/.rels' : relsPartFor(source);
  const data = parts[relsName];
  if (data === undefined) {
    return [];
  }
  return children(child(parseXml(strFromU8(data)), 'Relationships'), 'Relationship')
    .filter((r) => attr(r, 'TargetMode') !== 'External')
    .map((r) => ({
    id: attr(r, 'Id') ?? '',
    type: attr(r, 'Type') ?? '',
    target: resolveTarget(source, attr(r, 'Target') ?? ''),
  }));
}

export function readWorkbook(zip: Uint8Array): ReadWorkbook {
  const parts = unzipSync(zip);
  const xml = (part: string): XmlElement => {
    const data = parts[part];
    if (data === undefined) {
      throw new Error(`Missing part ${part}`);
    }
    return parseXml(strFromU8(data));
  };
  const wbPart = relationships(parts, '').find((r) => r.type.endsWith('/officeDocument'))?.target ?? '';
  const wbRels = relationships(parts, wbPart);
  const sstPart = wbRels.find((r) => r.type.endsWith('/sharedStrings'))?.target;
  const sst = sstPart === undefined ? [] : children(child(xml(sstPart), 'sst'), 'si').map((si) => text(child(si, 't')));
  const workbook = child(xml(wbPart), 'workbook');
  const sheets = children(child(workbook, 'sheets'), 'sheet').map((s): ReadSheet => {
    const relId = attr(s, 'r:id');
    const part = wbRels.find((r) => r.id === relId)?.target ?? '';
    const rows: ReadValue[][] = [];
    const formulas = new Map<string, string>();
    const sharedMasters = new Map<string, string>();
    for (const row of children(child(child(xml(part), 'worksheet'), 'sheetData'), 'row')) {
      for (const c of children(row, 'c')) {
        const ref = attr(c, 'r') ?? '';
        const { row: r, col } = decodeRef(ref);
        const type = attr(c, 't');
        const v = children(c, 'v')[0];
        const raw = v === undefined ? undefined : text(v);
        let value: ReadValue = null;
        if (type === 's') {
          value = sst[Number(raw)] ?? null;
        } else if (type === 'b') {
          value = raw === '1';
        } else if (type === 'str') {
          value = raw ?? null;
        } else if (type === 'inlineStr') {
          value = text(child(child(c, 'is'), 't'));
        } else if (raw !== undefined) {
          value = Number(raw);
        }
        const f = children(c, 'f')[0];
        if (f !== undefined) {
          const formula = text(f);
          const shared = attr(f, 't') === 'shared';
          formulas.set(ref, formula === '' && shared ? `shared:${attr(f, 'si') ?? ''}` : formula);
          if (shared && formula !== '') {
            sharedMasters.set(attr(f, 'si') ?? '', ref);
          }
        }
        while (rows.length <= r) {
          rows.push([]);
        }
        const target = rows[r] as ReadValue[];
        while (target.length <= col) {
          target.push(null);
        }
        target[col] = value;
      }
    }
    return { name: attr(s, 'name') ?? '', sheetId: Number(attr(s, 'sheetId')), part, rows, formulas, sharedMasters };
  });
  return { parts, sheets, xml };
}

/** Structural problems in an OPC package; an empty list means the package is consistent. */
export function packageProblems(zip: Uint8Array): string[] {
  const problems: string[] = [];
  const parts = unzipSync(zip);
  const names = Object.keys(parts);
  if (names[0] !== '[Content_Types].xml') {
    problems.push('[Content_Types].xml is not the first entry');
  }
  for (const name of names) {
    if (name.endsWith('.xml') || name.endsWith('.rels')) {
      try {
        SyntaxValidator.validate(strFromU8(parts[name] as Uint8Array));
      } catch (error: unknown) {
        problems.push(`${name} is not well-formed: ${error instanceof Error ? error.message : String(error)}`);
      }
    }
  }
  const types = child(parseXml(strFromU8(parts['[Content_Types].xml'] ?? new Uint8Array())), 'Types');
  const defaults = new Set(children(types, 'Default').map((d) => attr(d, 'Extension')));
  const overrides = new Set(children(types, 'Override').map((o) => (attr(o, 'PartName') ?? '').slice(1)));
  for (const override of overrides) {
    if (!(override in parts)) {
      problems.push(`Content type override for missing part ${override}`);
    }
  }
  for (const name of names) {
    if (name === '[Content_Types].xml') {
      continue;
    }
    const extension = name.slice(name.lastIndexOf('.') + 1);
    if (!overrides.has(name) && !defaults.has(extension)) {
      problems.push(`No content type for ${name}`);
    }
  }
  for (const name of ['', ...names.filter((n) => !n.endsWith('.rels'))]) {
    for (const rel of relationships(parts, name)) {
      if (!(rel.target in parts)) {
        problems.push(`${name || 'package'} → ${rel.target} (${rel.id}) does not exist`);
      }
    }
  }
  return problems;
}

/** Minimal compound file reader: returns stream path → bytes and checks sibling ordering. */
export function readCfb(data: Uint8Array): Map<string, Uint8Array> {
  const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
  const sector = (id: number): number => 512 * (id + 1);
  const fatSectors = view.getUint32(0x2c, true);
  const fat: number[] = [];
  for (let i = 0; i < fatSectors; i++) {
    const fs = view.getUint32(0x4c + i * 4, true);
    for (let j = 0; j < 128; j++) {
      fat.push(view.getUint32(sector(fs) + j * 4, true));
    }
  }
  const chain = (start: number): number[] => {
    const ids: number[] = [];
    for (let id = start; id !== 0xfffffffe; id = fat[id] as number) {
      if (ids.length > fat.length) {
        throw new Error('FAT chain loop');
      }
      ids.push(id);
    }
    return ids;
  };
  const readChain = (start: number, size: number): Uint8Array => {
    const out = new Uint8Array(chain(start).length * 512);
    chain(start).forEach((id, i) => {
      out.set(data.subarray(sector(id), sector(id) + 512), i * 512);
    });
    return out.subarray(0, size);
  };
  const dir = readChain(view.getUint32(0x30, true), chain(view.getUint32(0x30, true)).length * 512);
  const dv = new DataView(dir.buffer, dir.byteOffset, dir.byteLength);
  interface Entry { name: string; type: number; left: number; right: number; child: number; start: number; size: number }
  const entries: Entry[] = [];
  for (let off = 0; off < dir.length; off += 128) {
    const nameLength = dv.getUint16(off + 64, true);
    let name = '';
    for (let i = 0; i < nameLength / 2 - 1; i++) {
      name += String.fromCharCode(dv.getUint16(off + i * 2, true));
    }
    entries.push({ name, type: dir[off + 66] as number, left: dv.getUint32(off + 68, true), right: dv.getUint32(off + 72, true), child: dv.getUint32(off + 76, true), start: dv.getUint32(off + 116, true), size: dv.getUint32(off + 120, true) });
  }
  const root = entries[0] as Entry;
  const miniStream = root.size > 0 ? readChain(root.start, root.size) : new Uint8Array();
  const miniFat: number[] = [];
  const miniFatStart = view.getUint32(0x3c, true);
  if (miniFatStart !== 0xfffffffe) {
    const bytes = readChain(miniFatStart, view.getUint32(0x40, true) * 512);
    const mv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    for (let i = 0; i < bytes.length; i += 4) {
      miniFat.push(mv.getUint32(i, true));
    }
  }
  const readMini = (start: number, size: number): Uint8Array => {
    const out = new Uint8Array(size);
    let offset = 0;
    for (let id = start; id !== 0xfffffffe && offset < size; id = miniFat[id] as number) {
      out.set(miniStream.subarray(id * 64, Math.min(id * 64 + 64, id * 64 + size - offset)), offset);
      offset += 64;
    }
    return out;
  };
  const streams = new Map<string, Uint8Array>();
  const walk = (id: number, prefix: string): string[] => {
    if (id === 0xffffffff) {
      return [];
    }
    const entry = entries[id] as Entry;
    const left = walk(entry.left, prefix);
    const fullName = prefix + entry.name;
    if (entry.type === 2) {
      streams.set(fullName, entry.size === 0 ? new Uint8Array() : entry.size < 4096 ? readMini(entry.start, entry.size) : readChain(entry.start, entry.size));
    } else if (entry.type === 1) {
      walk(entry.child, `${fullName}/`);
    }
    const ordered = [...left, entry.name, ...walk(entry.right, prefix)];
    for (let i = 1; i < ordered.length; i++) {
      const a = ordered[i - 1] as string;
      const b = ordered[i] as string;
      if (a.length > b.length || (a.length === b.length && a.toUpperCase() >= b.toUpperCase())) {
        throw new Error(`CFB siblings out of order: ${a} before ${b}`);
      }
    }
    return ordered;
  };
  walk(root.child, '');
  return streams;
}
