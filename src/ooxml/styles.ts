import { canonical, childNamed, cloneElement, element, elements, getAttr, numberAttr, localName, parseXml, prefixOf, serializeDocument, setAttr, type XmlElement } from './xml';

/**
 * The workbook's style sheet (`xl/styles.xml`).
 *
 * `fingerprint` describes what a cell style looks like, independent of indexes, so styles can be
 * compared across versions. `StyleImporter` copies a style from another version into this style sheet,
 * reusing identical fonts, fills, borders, number formats and cell formats, and appending the rest.
 */

const MINIMAL_STYLES =
  '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font></fonts>' +
  '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
  '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
  '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
  '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>' +
  '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';

/** Order of the style sheet's child elements in the schema. */
const SECTION_ORDER = ['numFmts', 'fonts', 'fills', 'borders', 'cellStyleXfs', 'cellXfs', 'cellStyles', 'dxfs', 'tableStyles', 'colors', 'extLst'];

type Section = 'numFmts' | 'fonts' | 'fills' | 'borders' | 'cellStyleXfs' | 'cellXfs' | 'cellStyles' | 'dxfs';

export class Styles {
  private readonly fingerprints: (string | undefined)[] = [];

  private constructor(readonly root: XmlElement) {}

  static parse(xml: string, part: string): Styles {
    return new Styles(parseXml(xml, part));
  }

  static minimal(): Styles {
    return new Styles(parseXml(MINIMAL_STYLES, 'xl/styles.xml'));
  }

  section(name: Section): XmlElement | undefined {
    return childNamed(this.root, name);
  }

  items(name: Section): XmlElement[] {
    const section = this.section(name);
    return section === undefined ? [] : elements(section);
  }

  numFmtCode(id: number): string {
    const custom = this.items('numFmts').find((n) => getAttr(n, 'numFmtId') === String(id));
    return custom === undefined ? `#${id}` : (getAttr(custom, 'formatCode') ?? '');
  }

  /** Name of the named cell style an `xf` refers to. */
  cellStyleName(xfId: number): string {
    const style = this.items('cellStyles').find((s) => getAttr(s, 'xfId') === String(xfId));
    return style === undefined ? '' : (getAttr(style, 'name') ?? '');
  }

  /** What cell format `index` looks like, independent of indexes. `''` for an unknown index. */
  fingerprint(index: number): string {
    const cached = this.fingerprints[index];
    if (cached !== undefined) {
      return cached;
    }
    const xf = this.items('cellXfs')[index];
    if (xf === undefined) {
      return '';
    }
    const at = (section: Section, attr: string): string => {
      const item = this.items(section)[Number(getAttr(xf, attr) ?? '0')];
      return item === undefined ? '' : canonical(item);
    };
    const child = (name: string): string => {
      const found = childNamed(xf, name);
      return found === undefined ? '' : canonical(found);
    };
    const result = [
      this.numFmtCode(numberAttr(xf, 'numFmtId')),
      at('fonts', 'fontId'),
      at('fills', 'fillId'),
      at('borders', 'borderId'),
      child('alignment'),
      child('protection'),
      this.cellStyleName(numberAttr(xf, 'xfId')),
      getAttr(xf, 'quotePrefix') ?? '',
    ].join('\u0001');
    this.fingerprints[index] = result;
    return result;
  }

  /** Fingerprint of each named cell style, keyed by name. Used to detect changed style definitions. */
  namedStyles(): Map<string, string> {
    const out = new Map<string, string>();
    for (const style of this.items('cellStyles')) {
      const xf = this.items('cellStyleXfs')[numberAttr(style, 'xfId')];
      if (xf === undefined) {
        continue;
      }
      const at = (section: Section, attr: string): string => {
        const item = this.items(section)[Number(getAttr(xf, attr) ?? '0')];
        return item === undefined ? '' : canonical(item);
      };
      out.set(getAttr(style, 'name') ?? '', [this.numFmtCode(numberAttr(xf, 'numFmtId')), at('fonts', 'fontId'), at('fills', 'fillId'), at('borders', 'borderId'), canonical(xf)].join('\u0001'));
    }
    return out;
  }

  /** Canonical form of a differential format, used when comparing conditional formats across versions. */
  dxf(index: number): string {
    const item = this.items('dxfs')[index];
    return item === undefined ? '' : canonical(item);
  }

  ensureSection(name: Section): XmlElement {
    const existing = this.section(name);
    if (existing !== undefined) {
      return existing;
    }
    const created = element(prefixOf(this.root.name) + name, [['count', '0']]);
    const rank = SECTION_ORDER.indexOf(name);
    const index = this.root.children.findIndex((c) => c.kind === 'element' && SECTION_ORDER.indexOf(localName(c.name)) > rank);
    if (index < 0) {
      this.root.children.push(created);
    } else {
      this.root.children.splice(index, 0, created);
    }
    return created;
  }

  append(name: Section, item: XmlElement): number {
    const section = this.ensureSection(name);
    section.children.push(item);
    const count = elements(section).length;
    setAttr(section, 'count', String(count));
    return count - 1;
  }

  serialize(): string {
    return serializeDocument(this.root);
  }
}

/** Copies cell formats from other style sheets into `target`. */
export class StyleImporter {
  private readonly lookups = new Map<Section, Map<string, number>>();
  private readonly cache = new Map<Styles, Map<number, number>>();
  private changedFlag = false;

  constructor(readonly target: Styles) {}

  get changed(): boolean {
    return this.changedFlag;
  }

  private lookup(section: Section): Map<string, number> {
    let map = this.lookups.get(section);
    if (map === undefined) {
      map = new Map();
      this.target.items(section).forEach((item, i) => {
        const key = canonical(item);
        if (!map?.has(key)) {
          map?.set(key, i);
        }
      });
      this.lookups.set(section, map);
    }
    return map;
  }

  private findOrAppend(section: Section, item: XmlElement): number {
    const key = canonical(item);
    const map = this.lookup(section);
    const found = map.get(key);
    if (found !== undefined) {
      return found;
    }
    const index = this.target.append(section, item);
    map.set(key, index);
    this.changedFlag = true;
    return index;
  }

  private importNumFmt(source: Styles, id: number): number {
    const code = source.numFmtCode(id);
    if (code.startsWith('#') && /^#\d+$/.test(code)) {
      return id;
    }
    const existing = this.target.items('numFmts').find((n) => getAttr(n, 'formatCode') === code);
    if (existing !== undefined) {
      return Number(getAttr(existing, 'numFmtId'));
    }
    const used = this.target.items('numFmts').map((n) => numberAttr(n, 'numFmtId'));
    const next = Math.max(163, ...used) + 1;
    const prefix = prefixOf(this.target.root.name);
    this.target.append('numFmts', element(`${prefix}numFmt`, [['numFmtId', String(next)], ['formatCode', code]]));
    this.changedFlag = true;
    return next;
  }

  /** Remaps the font, fill, border and number format of a source `xf` into the target. */
  private remapXf(source: Styles, xf: XmlElement): XmlElement {
    const copy = cloneElement(xf);
    const map = (attr: string, section: Section): void => {
      const value = getAttr(xf, attr);
      if (value === undefined) {
        return;
      }
      const item = source.items(section)[Number(value)];
      if (item !== undefined) {
        setAttr(copy, attr, String(this.findOrAppend(section, cloneElement(item))));
      }
    };
    map('fontId', 'fonts');
    map('fillId', 'fills');
    map('borderId', 'borders');
    const numFmt = getAttr(xf, 'numFmtId');
    if (numFmt !== undefined) {
      setAttr(copy, 'numFmtId', String(this.importNumFmt(source, Number(numFmt))));
    }
    return copy;
  }

  private importStyleXf(source: Styles, xfId: number): number {
    const name = source.cellStyleName(xfId);
    if (name !== '') {
      const existing = this.target.items('cellStyles').find((s) => getAttr(s, 'name') === name);
      if (existing !== undefined) {
        return numberAttr(existing, 'xfId');
      }
    }
    const xf = source.items('cellStyleXfs')[xfId];
    if (xf === undefined) {
      return 0;
    }
    const index = this.findOrAppend('cellStyleXfs', this.remapXf(source, xf));
    const style = source.items('cellStyles').find((s) => getAttr(s, 'xfId') === String(xfId));
    if (name !== '' && style !== undefined) {
      const copy = cloneElement(style);
      setAttr(copy, 'xfId', String(index));
      this.target.append('cellStyles', copy);
      this.changedFlag = true;
    }
    return index;
  }

  /** Index in the target of a cell format equal to `source`'s format `index`. */
  importXf(source: Styles, index: number): number {
    if (source === this.target) {
      return index;
    }
    let cache = this.cache.get(source);
    if (cache === undefined) {
      cache = new Map();
      this.cache.set(source, cache);
    }
    const cached = cache.get(index);
    if (cached !== undefined) {
      return cached;
    }
    const xf = source.items('cellXfs')[index];
    let result = 0;
    if (xf !== undefined) {
      const fingerprint = source.fingerprint(index);
      // Fast path: the same index already looks the same in the target.
      if (this.target.fingerprint(index) === fingerprint) {
        result = index;
      } else {
        const copy = this.remapXf(source, xf);
        const xfId = getAttr(xf, 'xfId');
        if (xfId !== undefined) {
          setAttr(copy, 'xfId', String(this.importStyleXf(source, Number(xfId))));
        }
        result = this.findOrAppend('cellXfs', copy);
      }
    }
    cache.set(index, result);
    return result;
  }
}
