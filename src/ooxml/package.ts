import { escapeAttr, getAttr, childrenNamed, parseXmlBytes, XML_DECLARATION, type XmlElement } from './xml';
import { corruptWorkbook, writeZip, ZipArchive, type ZipLimits, type ZipWriteEntry } from './zip';

/**
 * An Open Packaging Conventions package over a zip archive. Part names have no leading slash
 * (`xl/workbook.xml`). Edits are kept in memory; `toZip` copies every untouched entry's compressed
 * bytes unchanged, in the original order, and appends new parts.
 */

export const REL = {
  officeDocument: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument',
  strictOfficeDocument: 'http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument',
  worksheet: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet',
  sharedStrings: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings',
  styles: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles',
  calcChain: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain',
  pivotTable: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable',
  pivotCacheDefinition: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition',
  pivotCacheRecords: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheRecords',
  table: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/table',
  drawing: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing',
  chart: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart',
  comments: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments',
  vmlDrawing: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing',
  hyperlink: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink',
  threadedComment: 'http://schemas.microsoft.com/office/2017/10/relationships/threadedComment',
  vbaProject: 'http://schemas.microsoft.com/office/2006/relationships/vbaProject',
} as const;

export const CONTENT_TYPE = {
  sharedStrings: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml',
  worksheet: 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml',
  relationships: 'application/vnd.openxmlformats-package.relationships+xml',
} as const;

export interface Relationship {
  readonly id: string;
  readonly type: string;
  /** Resolved part name for internal targets; the raw target for external ones. */
  readonly target: string;
  readonly external: boolean;
}

export function relsPartFor(part: string): string {
  if (part === '') {
    return '_rels/.rels';
  }
  const slash = part.lastIndexOf('/');
  return `${part.slice(0, slash + 1)}_rels/${part.slice(slash + 1)}.rels`;
}

export function resolveTarget(source: string, target: string): string {
  if (target.startsWith('/')) {
    return target.slice(1);
  }
  const segments = source.split('/').slice(0, -1);
  let decoded = target;
  try {
    decoded = decodeURI(target);
  } catch {
    // A malformed escape is kept literally; the part will simply not be found.
  }
  for (const segment of decoded.split('/')) {
    if (segment === '..') {
      segments.pop();
    } else if (segment !== '.' && segment !== '') {
      segments.push(segment);
    }
  }
  return segments.join('/');
}

/** Relative target from `source` to `part`, as Excel writes it. */
export function relativeTarget(source: string, part: string): string {
  const from = source.split('/').slice(0, -1);
  const to = part.split('/');
  let common = 0;
  while (common < from.length && common < to.length - 1 && from[common] === to[common]) {
    common++;
  }
  return [...from.slice(common).map(() => '..'), ...to.slice(common)].join('/');
}

export class Package {
  private readonly texts = new Map<string, Uint8Array>();
  private readonly removed = new Set<string>();
  private readonly added: string[] = [];
  private readonly relCache = new Map<string, Relationship[]>();
  readonly defaults = new Map<string, string>();
  readonly overrides = new Map<string, string>();
  private contentTypesChanged = false;

  private constructor(readonly zip: ZipArchive) {
    const types = parseXmlBytes(zip.read('[Content_Types].xml'), '[Content_Types].xml');
    for (const d of childrenNamed(types, 'Default')) {
      this.defaults.set((getAttr(d, 'Extension') ?? '').toLowerCase(), getAttr(d, 'ContentType') ?? '');
    }
    for (const o of childrenNamed(types, 'Override')) {
      this.overrides.set((getAttr(o, 'PartName') ?? '').replace(/^\//, ''), getAttr(o, 'ContentType') ?? '');
    }
  }

  static open(data: Uint8Array, limits?: ZipLimits): Package {
    const zip = ZipArchive.open(data, limits);
    if (!zip.has('[Content_Types].xml')) {
      corruptWorkbook('[Content_Types].xml is missing');
    }
    return new Package(zip);
  }

  has(part: string): boolean {
    return !this.removed.has(part) && (this.texts.has(part) || this.zip.has(part));
  }

  /** Part names in package order (original order, then added parts). */
  parts(): string[] {
    const names = this.zip.entries.map((e) => e.name).filter((n) => !this.removed.has(n) && !n.endsWith('/'));
    return [...names, ...this.added.filter((n) => !this.removed.has(n))];
  }

  read(part: string): Uint8Array {
    const changed = this.texts.get(part);
    if (changed !== undefined) {
      return changed;
    }
    if (this.removed.has(part)) {
      corruptWorkbook(`missing part ${part}`);
    }
    return this.zip.read(part);
  }

  xml(part: string): XmlElement {
    return parseXmlBytes(this.read(part), part);
  }

  write(part: string, data: Uint8Array | string, contentType?: string): void {
    const bytes = typeof data === 'string' ? new TextEncoder().encode(data) : data;
    if (!this.zip.has(part) && !this.texts.has(part)) {
      this.added.push(part);
    }
    this.removed.delete(part);
    this.texts.set(part, bytes);
    if (contentType !== undefined && this.contentType(part) !== contentType) {
      this.overrides.set(part, contentType);
      this.contentTypesChanged = true;
    }
    if (part.endsWith('.rels')) {
      this.relCache.delete(part);
    }
  }

  remove(part: string): void {
    this.removed.add(part);
    this.texts.delete(part);
    if (this.overrides.delete(part)) {
      this.contentTypesChanged = true;
    }
    this.relCache.delete(relsPartFor(part));
  }

  changed(part: string): boolean {
    return this.texts.has(part) || this.removed.has(part);
  }

  contentType(part: string): string | undefined {
    return this.overrides.get(part) ?? this.defaults.get(part.slice(part.lastIndexOf('.') + 1).toLowerCase());
  }

  ensureDefault(extension: string, contentType: string): void {
    if (!this.defaults.has(extension)) {
      this.defaults.set(extension, contentType);
      this.contentTypesChanged = true;
    }
  }

  rels(source: string): Relationship[] {
    const relsPart = relsPartFor(source);
    const cached = this.relCache.get(relsPart);
    if (cached !== undefined) {
      return cached;
    }
    const list: Relationship[] = [];
    if (this.has(relsPart)) {
      for (const r of childrenNamed(this.xml(relsPart), 'Relationship')) {
        const external = getAttr(r, 'TargetMode') === 'External';
        const target = getAttr(r, 'Target') ?? '';
        list.push({ id: getAttr(r, 'Id') ?? '', type: getAttr(r, 'Type') ?? '', target: external ? target : resolveTarget(source, target), external });
      }
    }
    this.relCache.set(relsPart, list);
    return list;
  }

  related(source: string, type: string): Relationship[] {
    return this.rels(source).filter((r) => r.type === type && !r.external);
  }

  setRels(source: string, list: readonly Relationship[]): void {
    const relsPart = relsPartFor(source);
    if (list.length === 0) {
      if (this.has(relsPart)) {
        this.remove(relsPart);
      }
      this.relCache.set(relsPart, []);
      return;
    }
    let xml = `${XML_DECLARATION}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`;
    for (const rel of list) {
      const target = rel.external ? rel.target : relativeTarget(source, rel.target);
      xml += `<Relationship Id="${escapeAttr(rel.id)}" Type="${escapeAttr(rel.type)}" Target="${escapeAttr(target)}"${rel.external ? ' TargetMode="External"' : ''}/>`;
    }
    this.write(relsPart, `${xml}</Relationships>`);
    this.ensureDefault('rels', CONTENT_TYPE.relationships);
    this.relCache.set(relsPart, [...list]);
  }

  /** Adds a relationship and returns its id. */
  addRel(source: string, type: string, target: string, external = false): string {
    const list = this.rels(source);
    let n = list.length + 1;
    while (list.some((r) => r.id === `rId${n}`)) {
      n++;
    }
    const id = `rId${n}`;
    this.setRels(source, [...list, { id, type, target, external }]);
    return id;
  }

  /** A part name that does not exist yet: `xl/worksheets/sheet7.xml` from the pattern `xl/worksheets/sheet{n}.xml`. */
  freeName(pattern: string): string {
    const taken = new Set(this.parts().map((p) => p.toLowerCase()));
    for (let n = 1; ; n++) {
      const name = pattern.replace('{n}', String(n));
      if (!taken.has(name.toLowerCase())) {
        return name;
      }
    }
  }

  toZip(): Uint8Array {
    if (this.contentTypesChanged) {
      let xml = `${XML_DECLARATION}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`;
      for (const [extension, type] of this.defaults) {
        xml += `<Default Extension="${escapeAttr(extension)}" ContentType="${escapeAttr(type)}"/>`;
      }
      for (const [part, type] of this.overrides) {
        if (this.has(part)) {
          xml += `<Override PartName="/${escapeAttr(part)}" ContentType="${escapeAttr(type)}"/>`;
        }
      }
      this.texts.set('[Content_Types].xml', new TextEncoder().encode(`${xml}</Types>`));
    }
    const entries: ZipWriteEntry[] = [];
    for (const name of this.parts()) {
      const data = this.texts.get(name);
      const original = this.zip.entry(name);
      entries.push(data === undefined && original !== undefined ? { name, copy: original, from: this.zip } : { name, data: data ?? new Uint8Array() });
    }
    // [Content_Types].xml must stay the first entry.
    entries.sort((a, b) => (a.name === '[Content_Types].xml' ? -1 : b.name === '[Content_Types].xml' ? 1 : 0));
    return writeZip(entries);
  }
}
