import { strToU8, zipSync, type Zippable } from 'fflate';
import { attrs, NS, XML_DECLARATION } from './xml';

/** Fixed timestamp (local components) so generated zips are byte-identical on every run. */
const FIXED_MTIME = new Date(2026, 0, 1, 0, 0, 0);

interface Relationship {
  readonly id: string;
  readonly type: string;
  readonly target: string;
  readonly external?: boolean;
}

/**
 * Assembles an Open Packaging Conventions package: parts, content types and relationships.
 * Part names are absolute without the leading slash, for example `xl/workbook.xml`.
 */
export class PackageBuilder {
  private readonly parts = new Map<string, Uint8Array>();
  private readonly overrides = new Map<string, string>();
  private readonly defaults = new Map<string, string>([
    ['rels', 'application/vnd.openxmlformats-package.relationships+xml'],
    ['xml', 'application/xml'],
  ]);
  private readonly relationships = new Map<string, Relationship[]>();

  addPart(name: string, content: string | Uint8Array, contentType?: string): void {
    if (this.parts.has(name)) {
      throw new Error(`Duplicate part ${name}`);
    }
    this.parts.set(name, typeof content === 'string' ? strToU8(content) : content);
    if (contentType !== undefined) {
      this.overrides.set(name, contentType);
    }
  }

  addDefault(extension: string, contentType: string): void {
    this.defaults.set(extension, contentType);
  }

  /**
   * Adds a relationship from `source` (a part name, or '' for the package) and returns its id.
   * `target` is relative to the source part's folder.
   */
  relate(source: string, type: string, target: string, external = false): string {
    const list = this.relationships.get(source) ?? [];
    const id = `rId${list.length + 1}`;
    list.push(external ? { id, type, target, external } : { id, type, target });
    this.relationships.set(source, list);
    return id;
  }

  toZip(): Uint8Array {
    const files: Zippable = {};
    const add = (name: string, data: Uint8Array): void => {
      files[name] = [data, { mtime: FIXED_MTIME, level: 6 }];
    };

    add('[Content_Types].xml', strToU8(this.contentTypesXml()));
    for (const [source, list] of this.relationships) {
      add(relsPartName(source), strToU8(relationshipsXml(list)));
    }
    for (const [name, data] of this.parts) {
      add(name, data);
    }
    return zipSync(files);
  }

  private contentTypesXml(): string {
    let xml = `${XML_DECLARATION}<Types xmlns="${NS.contentTypes}">`;
    for (const [extension, type] of this.defaults) {
      xml += `<Default${attrs({ Extension: extension, ContentType: type })}/>`;
    }
    for (const [name, type] of this.overrides) {
      xml += `<Override${attrs({ PartName: `/${name}`, ContentType: type })}/>`;
    }
    return `${xml}</Types>`;
  }
}

export function relsPartName(source: string): string {
  if (source === '') {
    return '_rels/.rels';
  }
  const slash = source.lastIndexOf('/');
  const folder = slash >= 0 ? source.slice(0, slash + 1) : '';
  return `${folder}_rels/${source.slice(slash + 1)}.rels`;
}

function relationshipsXml(list: readonly Relationship[]): string {
  let xml = `${XML_DECLARATION}<Relationships xmlns="${NS.pkgRel}">`;
  for (const rel of list) {
    xml += `<Relationship${attrs({ Id: rel.id, Type: rel.type, Target: rel.target, TargetMode: rel.external === true ? 'External' : undefined })}/>`;
  }
  return `${xml}</Relationships>`;
}
