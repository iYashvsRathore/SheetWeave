import { canonical, childNamed, childrenNamed, cloneElement, elements, localName, parseXml, prefixOf, serializeDocument, setAttr, textOf, type XmlElement } from './xml';

/**
 * The shared string table. Each item is kept as its `<si>` element so rich text and phonetic runs
 * survive when a string is copied between versions.
 */
export class SharedStrings {
  readonly items: XmlElement[];
  private texts: (string | undefined)[] = [];

  private constructor(readonly root: XmlElement) {
    this.items = childrenNamed(root, 'si');
  }

  static parse(xml: string, part: string): SharedStrings {
    return new SharedStrings(parseXml(xml, part));
  }

  static empty(): SharedStrings {
    return new SharedStrings(parseXml('<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="0" uniqueCount="0"/>', 'xl/sharedStrings.xml'));
  }

  /** Plain text of item `index` (runs joined, phonetic hints left out), or `undefined` when out of range. */
  text(index: number): string | undefined {
    const cached = this.texts[index];
    if (cached !== undefined) {
      return cached;
    }
    const si = this.items[index];
    if (si === undefined) {
      return undefined;
    }
    let text = '';
    for (const child of elements(si)) {
      const name = localName(child.name);
      if (name === 't') {
        text += textOf(child);
      } else if (name === 'r') {
        const t = childNamed(child, 't');
        text += t === undefined ? '' : textOf(t);
      }
    }
    this.texts[index] = text;
    return text;
  }
}

/** Builds the merged shared string table: the current table plus strings imported from other versions. */
export class SharedStringWriter {
  private readonly index = new Map<string, number>();
  private readonly items: XmlElement[];
  private added = 0;

  constructor(private readonly target: SharedStrings) {
    this.items = [...target.items];
    this.items.forEach((si, i) => {
      const key = canonical(si);
      if (!this.index.has(key)) {
        this.index.set(key, i);
      }
    });
  }

  get changed(): boolean {
    return this.added > 0;
  }

  /** Index of `si` in the merged table, appending it when it is new. */
  add(si: XmlElement): number {
    const key = canonical(si);
    const found = this.index.get(key);
    if (found !== undefined) {
      return found;
    }
    const copy = cloneElement(si);
    copy.name = prefixOf(this.target.root.name) + 'si';
    this.items.push(copy);
    this.added++;
    this.index.set(key, this.items.length - 1);
    return this.items.length - 1;
  }

  serialize(referenceCount: number): string {
    const root = this.target.root;
    root.children = [...root.children.filter((c) => !(c.kind === 'element' && localName(c.name) === 'si')), ...this.items];
    // Keep any extLst after the items.
    const ext = root.children.filter((c) => c.kind === 'element' && localName(c.name) === 'extLst');
    root.children = [...root.children.filter((c) => !ext.includes(c)), ...ext];
    setAttr(root, 'count', String(referenceCount));
    setAttr(root, 'uniqueCount', String(this.items.length));
    return serializeDocument(root);
  }
}
