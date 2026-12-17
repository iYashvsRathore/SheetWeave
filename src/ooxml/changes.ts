import { createHash } from 'node:crypto';
import type { SheetDiff, Side, Version, WorkbookDiff, WorkbookResult } from '../engine';
import type { IncomingChange, WriteBlocker } from './issues';
import { AxisMap, comparisonLayout, resultLayout, type SheetLayout } from './layout';
import { REL, type Package } from './package';
import type { SourceSheet, SourceWorkbook } from './reader';
import { retargetFormula, retargetRef, retargetSqref, type RefResolver } from './references';
import { canonical, childNamed, childrenNamed, cloneElement, decodeXml, descendants, elements, getAttr, numberAttr, localName, parseXml, prefixOf, setAttr, setText, textOf, type XmlElement } from './xml';
import type { MergeSources } from './writer';

/**
 * Finds changes incoming made outside the cell data that the writer would lose, because it starts
 * from the current workbook: macros, defined names, style definitions, sheet settings, column and row
 * formats, conditional formats, validation, hyperlinks, filters, tables, drawings, charts, notes and
 * other parts.
 *
 * Settings are compared in base coordinates, so a conditional format that only grew over rows incoming
 * inserted is not a change. A change counts only when incoming differs from the base and from current
 * (so a change both sides made is not reported). Volatile state that Excel rewrites on every save is
 * ignored: the active cell, selection, scroll position, selected tab, window size, calculation engine
 * version, document properties and the thumbnail.
 */

type Normalised = Map<string, string>;

const IGNORED_WORKBOOK_RELS = new Set<string>([
  REL.worksheet,
  REL.sharedStrings,
  REL.styles,
  REL.calcChain,
  REL.pivotCacheDefinition,
  REL.vbaProject,
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartsheet',
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/volatileDependencies',
]);

const IGNORED_ROOT_RELS = new Set([
  'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties',
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties',
  'http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail',
  REL.officeDocument,
]);

const SHEET_CATEGORIES: Readonly<Record<string, IncomingChange>> = {
  sheetViews: 'sheet-view',
  cols: 'column-format',
  mergeCells: 'merged-cells',
  conditionalFormatting: 'conditional-formatting',
  dataValidations: 'data-validation',
  hyperlinks: 'hyperlinks',
  autoFilter: 'autofilter',
  sortState: 'autofilter',
};

/** Elements handled elsewhere (cell data, or related parts compared on their own). */
const SKIPPED_SHEET_ELEMENTS = new Set(['sheetData', 'dimension', 'drawing', 'legacyDrawing', 'legacyDrawingHF', 'tableParts']);

function hash(data: Uint8Array): string {
  return createHash('sha256').update(data).digest('hex');
}

interface Side3 {
  readonly incoming: SourceWorkbook;
  /** What incoming is compared with: the base, or current when there is no base. */
  readonly reference: SourceWorkbook;
  readonly referenceVersion: 'base' | 'current';
  readonly current: SourceWorkbook;
}

class Detector {
  readonly blockers: WriteBlocker[] = [];
  private readonly sheetByName: Record<Version, Map<string, SheetDiff>> = { base: new Map(), current: new Map(), incoming: new Map() };

  constructor(
    private readonly v: Side3,
    private readonly diff: WorkbookDiff,
    private readonly result: Extract<WorkbookResult, { kind: 'merge' }>,
  ) {
    for (const sheet of diff.sheets) {
      for (const version of ['base', 'current', 'incoming'] as const) {
        const name = sheet.names[version];
        if (name !== undefined) {
          this.sheetByName[version].set(name.toLowerCase(), sheet);
        }
      }
    }
  }

  private workbook(version: Version): SourceWorkbook {
    return version === 'incoming' ? this.v.incoming : version === 'current' ? this.v.current : this.v.reference;
  }

  /** Layout of `version`'s sheet in reference coordinates. */
  private layout(sheet: SheetDiff, version: Version): SheetLayout | undefined {
    const target = this.v.referenceVersion;
    const rows = sheet.rows[version];
    if (rows === undefined || sheet.rows[target] === undefined) {
      return undefined;
    }
    if (version === target) {
      return { rows: AxisMap.identity(rows.length, 1_048_576), cols: AxisMap.identity(sheet.columns.filter((c) => c[version] !== undefined).length, 16_384) };
    }
    return comparisonLayout(sheet, version as Side, target);
  }

  private resolver(version: Version, own: SheetDiff | undefined): RefResolver {
    return {
      sheet: (name) => {
        const sheet = name === undefined ? own : this.sheetByName[version].get(name.toLowerCase());
        const layout = sheet === undefined ? undefined : this.layout(sheet, version);
        return sheet === undefined || layout === undefined ? undefined : { layout, present: true, prefix: `#${sheet.key}` };
      },
      keepExternal: true,
      stableLayout: true,
    };
  }

  private formula(text: string, version: Version, own: SheetDiff | undefined): string {
    return retargetFormula(text, this.resolver(version, own)).text;
  }

  private report(change: IncomingChange, where: { sheet?: string; part?: string; cell?: string; name?: string } = {}): void {
    this.blockers.push({ code: 'incoming-change', change, ...where });
  }

  /** Reports `change` when incoming differs from the reference and from current. */
  private compare(change: IncomingChange, norm: (version: Version) => Normalised | undefined, where: { sheet?: string; part?: string } = {}): void {
    const incoming = norm('incoming');
    const reference = norm(this.v.referenceVersion);
    if (incoming === undefined || reference === undefined) {
      return;
    }
    const current = this.v.referenceVersion === 'current' ? reference : norm('current');
    const keys = new Set([...incoming.keys(), ...reference.keys()]);
    for (const key of keys) {
      const value = incoming.get(key);
      if (value !== reference.get(key) && value !== current?.get(key)) {
        this.report(change, { ...where, ...(key === '' || key.startsWith('#') ? {} : { name: key }) });
        return;
      }
    }
  }

  run(): WriteBlocker[] {
    this.compare('vba', (v) => new Map([['#vba', this.relatedBytes(this.workbook(v), REL.vbaProject)]]));
    this.compare('defined-names', (v) => this.definedNames(v));
    this.compare('style-definitions', (v) => this.styleDefinitions(v));
    this.compare('workbook-settings', (v) => this.workbookSettings(v));
    this.compare('workbook-part', (v) => this.workbookParts(v));
    this.compare('pivot-cache', (v) => this.pivotCaches(v));
    this.compare('sheet-order', (v) => new Map([['#order', this.sheetOrder(v)]]));
    this.compare('sheet-visibility', (v) => this.sheetVisibility(v));
    for (const sheet of this.diff.sheets) {
      this.compareSheet(sheet);
    }
    return this.blockers;
  }

  // -------------------------------------------------------------------------------------------
  // Workbook level
  // -------------------------------------------------------------------------------------------

  private relatedBytes(wb: SourceWorkbook, type: string): string {
    return wb.workbookRels
      .filter((r) => r.type === type && !r.external && wb.pkg.has(r.target))
      .map((r) => hash(wb.pkg.read(r.target)))
      .join(',');
  }

  private definedNames(version: Version): Normalised {
    const wb = this.workbook(version);
    const out: Normalised = new Map();
    for (const name of wb.definedNames) {
      const entry = name.localSheetId === undefined ? undefined : wb.entries[name.localSheetId];
      const own = entry === undefined ? undefined : this.sheetByName[version].get(entry.name.toLowerCase());
      // Names of sheets the result drops, or copies whole from incoming (with their names), are not compared.
      if (entry !== undefined && own !== undefined && (!this.result.sheets.some((s) => s.key === own.key) || own.names.current === undefined)) {
        continue;
      }
      const scope = entry === undefined ? '' : `@${own?.key ?? entry.name}`;
      const attrs = name.element.attrs.filter(([n]) => n !== 'localSheetId' && n !== 'name').map(([n, v]) => `${n}=${v}`).sort().join(' ');
      out.set(`${name.name}${scope}`, `${attrs}|${this.formula(name.formula, version, own)}`);
    }
    return out;
  }

  private styleDefinitions(version: Version): Normalised {
    const styles = this.workbook(version).styles;
    const out: Normalised = new Map(styles.namedStyles());
    const tableStyles = styles.root.children.find((c): c is XmlElement => c.kind === 'element' && localName(c.name) === 'tableStyles');
    out.set('#tableStyles', tableStyles === undefined ? '' : canonical(tableStyles));
    return out;
  }

  private workbookSettings(version: Version): Normalised {
    const dom = this.workbook(version).workbookDom;
    const out: Normalised = new Map();
    const pr = childNamed(dom, 'workbookPr');
    out.set('#date1904', pr === undefined ? '' : (getAttr(pr, 'date1904') ?? ''));
    for (const name of ['workbookProtection', 'fileSharing', 'functionGroups', 'smartTagPr', 'smartTagTypes', 'webPublishing', 'fileRecoveryPr', 'webPublishObjects', 'customWorkbookViews', 'oleSize']) {
      const el = childNamed(dom, name);
      out.set(`#${name}`, el === undefined ? '' : canonical(el));
    }
    return out;
  }

  private workbookParts(version: Version): Normalised {
    const wb = this.workbook(version);
    const out: Normalised = new Map();
    const add = (type: string, target: string, pkg: Package): void => {
      const key = `#${type}`;
      out.set(key, `${out.get(key) ?? ''}${hash(pkg.read(target))},`);
    };
    for (const rel of wb.workbookRels) {
      if (!rel.external && !IGNORED_WORKBOOK_RELS.has(rel.type) && wb.pkg.has(rel.target)) {
        add(rel.type, rel.target, wb.pkg);
      }
    }
    for (const rel of wb.pkg.rels('')) {
      if (!rel.external && !IGNORED_ROOT_RELS.has(rel.type) && wb.pkg.has(rel.target)) {
        add(rel.type, rel.target, wb.pkg);
      }
    }
    // Chart sheets and other non-worksheet sheets: their names and content.
    for (const entry of wb.entries) {
      if (entry.type !== REL.worksheet) {
        out.set(`#sheet:${entry.name}`, this.partTree(wb.pkg, entry.part, version));
      }
    }
    return out;
  }

  /** Normalised content of a part and everything it relates to (charts normalised, others hashed). */
  private partTree(pkg: Package, part: string, version: Version, seen = new Set<string>()): string {
    if (seen.has(part) || !pkg.has(part)) {
      return '';
    }
    seen.add(part);
    const type = pkg.contentType(part) ?? '';
    const own = type.includes('drawingml.chart') || type.includes('chartex') ? this.chart(pkg, part, version) : hash(pkg.read(part));
    const related = pkg
      .rels(part)
      .filter((r) => !r.external)
      .map((r) => `${r.type}>${this.partTree(pkg, r.target, version, seen)}`);
    return `${own}[${related.join(',')}]`;
  }

  private chart(pkg: Package, part: string, version: Version): string {
    const chart = parseXml(decodeXml(pkg.read(part), part), part);
    const strip = (el: XmlElement): void => {
      el.children = el.children.filter((c) => !(c.kind === 'element' && ['numCache', 'strCache', 'multiLvlStrCache', 'externalData'].includes(localName(c.name))));
      for (const child of elements(el)) {
        if (localName(child.name) === 'f') {
          setText(child, this.formula(textOf(child), version, undefined));
        } else {
          strip(child);
        }
      }
    };
    strip(chart);
    return canonical(chart);
  }

  private pivotCaches(version: Version): Normalised {
    const wb = this.workbook(version);
    const out: Normalised = new Map();
    wb.workbookRels
      .filter((r) => r.type === REL.pivotCacheDefinition && !r.external && wb.pkg.has(r.target))
      .forEach((rel, i) => {
        const def = wb.pkg.xml(rel.target);
        for (const attr of ['refreshedDate', 'refreshedDateIso', 'refreshedBy', 'recordCount', 'refreshOnLoad', 'r:id', 'createdVersion', 'refreshedVersion', 'minRefreshableVersion', 'upgradeOnRefresh']) {
          setAttr(def, attr, undefined);
        }
        for (const el of descendants(def)) {
          if (localName(el.name) === 'sharedItems') {
            el.attrs = [];
            el.children = [];
          }
          if (localName(el.name) === 'worksheetSource') {
            const sheetName = getAttr(el, 'sheet');
            const sheet = sheetName === undefined ? undefined : this.sheetByName[version].get(sheetName.toLowerCase());
            const layout = sheet === undefined ? undefined : this.layout(sheet, version);
            const ref = getAttr(el, 'ref');
            if (sheet !== undefined) {
              setAttr(el, 'sheet', `#${sheet.key}`);
            }
            if (ref !== undefined && layout !== undefined) {
              setAttr(el, 'ref', retargetRef(ref, layout).text ?? '#removed');
            }
          }
        }
        out.set(`#${i}`, canonical(def));
      });
    return out;
  }

  private sheetOrder(version: Version): string {
    const keys = this.workbook(version).sheets.map((s) => this.sheetByName[version].get(s.name.toLowerCase())?.key ?? '');
    // Only sheets every compared version has: added and deleted sheets are conflicts of their own.
    const common = new Set(this.diff.sheets.filter((s) => s.names.incoming !== undefined && s.names[this.v.referenceVersion] !== undefined && s.names.current !== undefined).map((s) => s.key));
    return keys.filter((k) => common.has(k)).join(',');
  }

  private sheetVisibility(version: Version): Normalised {
    const wb = this.workbook(version);
    const out: Normalised = new Map();
    const sheets = childrenNamed(childNamed(wb.workbookDom, 'sheets') as XmlElement, 'sheet');
    for (const el of sheets) {
      const name = getAttr(el, 'name') ?? '';
      const sheet = this.sheetByName[version].get(name.toLowerCase());
      // Added, deleted and renamed sheets are conflicts of their own; compare sheets every version has.
      if (sheet === undefined || sheet.names.incoming === undefined || sheet.names.current === undefined || sheet.names[this.v.referenceVersion] === undefined) {
        continue;
      }
      out.set(`#${sheet.key}`, getAttr(el, 'state') ?? 'visible');
    }
    return out;
  }

  // -------------------------------------------------------------------------------------------
  // Sheet level
  // -------------------------------------------------------------------------------------------

  private sheetSource(sheet: SheetDiff, version: Version): SourceSheet | undefined {
    const name = sheet.names[version];
    return name === undefined ? undefined : this.workbook(version).sheets.find((s) => s.name === name);
  }

  private compareSheet(sheet: SheetDiff): void {
    const resultSheet = this.result.sheets.find((s) => s.key === sheet.key);
    if (resultSheet === undefined || sheet.names.current === undefined || sheet.names.incoming === undefined || sheet.names[this.v.referenceVersion] === undefined) {
      return;
    }
    const where = { sheet: resultSheet.name };
    const norms = new Map<Version, Map<IncomingChange, Normalised>>();
    const norm = (version: Version): Map<IncomingChange, Normalised> | undefined => {
      let found = norms.get(version);
      if (found === undefined) {
        const source = this.sheetSource(sheet, version);
        const layout = this.layout(sheet, version);
        if (source === undefined || layout === undefined) {
          return undefined;
        }
        found = this.sheetNorms(sheet, version, source, layout);
        norms.set(version, found);
      }
      return found;
    };
    const categories = new Set<IncomingChange>();
    for (const version of ['incoming', this.v.referenceVersion, 'current'] as const) {
      for (const key of norm(version)?.keys() ?? []) {
        categories.add(key);
      }
    }
    for (const category of categories) {
      this.compare(category, (v) => norm(v)?.get(category) ?? new Map(), where);
    }
    this.compareRowFormats(sheet, resultSheet.name);
  }

  private add(map: Map<IncomingChange, Normalised>, category: IncomingChange, key: string, value: string): void {
    let inner = map.get(category);
    if (inner === undefined) {
      inner = new Map();
      map.set(category, inner);
    }
    inner.set(key, `${inner.get(key) ?? ''}${value}\u0001`);
  }

  private sheetNorms(sheet: SheetDiff, version: Version, source: SourceSheet, layout: SheetLayout): Map<IncomingChange, Normalised> {
    const out = new Map<IncomingChange, Normalised>();
    const wb = this.workbook(version);
    const relTarget = new Map(source.rels.map((r) => [r.id, r]));
    for (const child of elements(cloneElement(source.dom))) {
      const local = localName(child.name);
      if (SKIPPED_SHEET_ELEMENTS.has(local)) {
        continue;
      }
      const category = SHEET_CATEGORIES[local] ?? 'sheet-settings';
      if (local === 'cols') {
        this.columnNorms(out, child, layout, wb);
        continue;
      }
      this.normaliseElement(child, sheet, version, layout, wb, relTarget);
      if (local === 'mergeCells' || local === 'conditionalFormatting' || local === 'dataValidations' || local === 'hyperlinks') {
        const items = local === 'conditionalFormatting' ? [child] : elements(child);
        for (const item of items) {
          this.add(out, category, `#${canonical(item)}`, '');
        }
        if (items.length === 0) {
          this.add(out, category, '#', '');
        }
        continue;
      }
      this.add(out, category, `#${local}`, canonical(child));
    }
    for (const rel of source.rels) {
      if (rel.external || !wb.pkg.has(rel.target)) {
        continue;
      }
      switch (rel.type) {
        case REL.table: {
          const table = wb.pkg.xml(rel.target);
          this.normaliseElement(table, sheet, version, layout, wb, relTarget);
          setAttr(table, 'id', undefined);
          this.add(out, 'table', getAttr(table, 'name') ?? '', canonical(table));
          break;
        }
        case REL.comments: {
          const comments = wb.pkg.xml(rel.target);
          const authors = childrenNamed(childNamed(comments, 'authors') ?? comments, 'author').map(textOf);
          for (const comment of childrenNamed(childNamed(comments, 'commentList') ?? comments, 'comment')) {
            const ref = retargetRef(getAttr(comment, 'ref') ?? '', layout).text ?? '#added';
            const text = childNamed(comment, 'text');
            this.add(out, 'notes', `#${ref}`, `${authors[numberAttr(comment, 'authorId')] ?? ''}|${text === undefined ? '' : canonical(text)}`);
          }
          this.add(out, 'notes', '#', '');
          break;
        }
        case REL.threadedComment: {
          const threads = wb.pkg.xml(rel.target);
          for (const thread of elements(threads)) {
            setAttr(thread, 'ref', retargetRef(getAttr(thread, 'ref') ?? '', layout).text ?? '#added');
            this.add(out, 'comments', `#${canonical(thread)}`, '');
          }
          this.add(out, 'comments', '#', '');
          break;
        }
        case REL.drawing: {
          this.add(out, 'drawing', '#', this.drawing(wb.pkg, rel.target, version, layout));
          wb.pkg
            .rels(rel.target)
            .filter((r) => r.type === REL.chart && !r.external && wb.pkg.has(r.target))
            .forEach((chart, i) => {
              this.add(out, 'chart', `#${i}`, this.chart(wb.pkg, chart.target, version));
            });
          break;
        }
        case REL.pivotTable: {
          const pivot = wb.pkg.xml(rel.target);
          for (const attr of ['cacheId', 'updatedVersion', 'createdVersion', 'minRefreshableVersion']) {
            setAttr(pivot, attr, undefined);
          }
          pivot.children = pivot.children.filter((c) => !(c.kind === 'element' && ['location', 'rowItems', 'colItems'].includes(localName(c.name))));
          for (const el of descendants(pivot)) {
            if (localName(el.name) === 'items') {
              el.children = [];
            }
            setAttr(el, 'count', undefined);
          }
          this.add(out, 'pivot-table', getAttr(pivot, 'name') ?? '', canonical(pivot));
          break;
        }
        case REL.vmlDrawing:
        case 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/printerSettings':
          break;
        default:
          if (rel.type !== REL.hyperlink) {
            this.add(out, 'sheet-settings', `#${rel.type}`, this.partTree(wb.pkg, rel.target, version));
          }
      }
    }
    return out;
  }

  /** Normalises references in a sheet element so it can be compared in reference coordinates. */
  private normaliseElement(root: XmlElement, sheet: SheetDiff, version: Version, layout: SheetLayout, wb: SourceWorkbook, rels: Map<string, { target: string; external: boolean }>): void {
    const local = localName(root.name);
    if (local === 'sheetViews') {
      for (const view of childrenNamed(root, 'sheetView')) {
        for (const attr of ['tabSelected', 'topLeftCell', 'zoomScaleNormal', 'zoomScalePageLayoutView', 'zoomScaleSheetLayoutView']) {
          setAttr(view, attr, undefined);
        }
        view.children = view.children.filter((c) => !(c.kind === 'element' && localName(c.name) === 'selection'));
        for (const pane of childrenNamed(view, 'pane')) {
          setAttr(pane, 'topLeftCell', undefined);
          setAttr(pane, 'activePane', undefined);
        }
      }
      return;
    }
    const filterStart = local === 'autoFilter' ? getAttr(root, 'ref') : undefined;
    for (const el of descendants(root)) {
      const name = localName(el.name);
      for (const [attr, value] of [...el.attrs]) {
        const attrLocal = localName(attr);
        if (attrLocal === 'sqref') {
          setAttr(el, attr, retargetSqref(value, layout).text ?? '#removed');
        } else if ((attrLocal === 'ref' && name !== 'hyperlink') || (attr === 'r' && (name === 'cellWatch' || name === 'inputCells'))) {
          setAttr(el, attr, retargetRef(value, layout).text ?? '#removed');
        } else if (attr === 'r:id' || (prefixOf(attr) === 'r:' && attrLocal === 'id')) {
          const rel = rels.get(value);
          setAttr(el, attr, rel === undefined ? '' : rel.external ? rel.target : hash(wb.pkg.read(rel.target)));
        } else if (attr === 'dxfId') {
          setAttr(el, attr, wb.styles.dxf(Number(value)));
        } else if (attr === 'priority' || (attr === 'id' && name === 'table') || (attr === 'id' && name === 'tableColumn')) {
          setAttr(el, attr, undefined);
        }
      }
      if (name === 'hyperlink') {
        const ref = getAttr(el, 'ref');
        if (ref !== undefined) {
          setAttr(el, 'ref', retargetRef(ref, layout).text ?? '#added');
        }
        const location = getAttr(el, 'location');
        if (location !== undefined) {
          setAttr(el, 'location', this.formula(location, version, sheet));
        }
      }
      if (name === 'formula' || name === 'formula1' || name === 'formula2' || (name === 'f' && el !== root) || name === 'calculatedColumnFormula' || name === 'totalsRowFormula') {
        setText(el, this.formula(textOf(el), version, sheet));
      } else if (name === 'sqref' && el !== root) {
        setText(el, retargetSqref(textOf(el), layout).text ?? '#removed');
      } else if (name === 'brk') {
        const axis = local === 'rowBreaks' ? layout.rows : layout.cols;
        setAttr(el, 'id', String(axis.index(numberAttr(el, 'id')) ?? '#added'));
      } else if (name === 'filterColumn' && filterStart !== undefined) {
        const start = /^\$?([A-Z]+)/.exec(filterStart)?.[1] ?? 'A';
        let col = 0;
        for (const ch of start) {
          col = col * 26 + ch.charCodeAt(0) - 64;
        }
        const target = layout.cols.index(col - 1 + numberAttr(el, 'colId'));
        setAttr(el, 'colId', target === undefined ? '#added' : `@${target}`);
      }
    }
  }

  private columnNorms(out: Map<IncomingChange, Normalised>, cols: XmlElement, layout: SheetLayout, wb: SourceWorkbook): void {
    for (const col of childrenNamed(cols, 'col')) {
      const min = numberAttr(col, 'min', 1) - 1;
      const max = Math.min(numberAttr(col, 'max', 1) - 1, min + 16_384);
      const attrs = col.attrs
        .filter(([n]) => n !== 'min' && n !== 'max')
        .map(([n, v]) => (n === 'style' ? `style=${wb.styles.fingerprint(Number(v))}` : `${n}=${v}`))
        .sort()
        .join(' ');
      for (let c = min; c <= max; c++) {
        const target = layout.cols.index(c);
        if (target !== undefined) {
          this.add(out, 'column-format', `#${target}`, attrs);
        }
      }
    }
    this.add(out, 'column-format', '#', '');
  }

  private drawing(pkg: Package, part: string, version: Version, layout: SheetLayout): string {
    const drawing = pkg.xml(part);
    const rels = new Map(pkg.rels(part).map((r) => [r.id, r]));
    for (const anchor of elements(drawing)) {
      for (const marker of [childNamed(anchor, 'from'), childNamed(anchor, 'to')]) {
        if (marker === undefined) {
          continue;
        }
        for (const [name, axis] of [['row', layout.rows], ['col', layout.cols]] as const) {
          const el = childNamed(marker, name);
          if (el !== undefined) {
            setText(el, String(axis.index(Number(textOf(el))) ?? '#added'));
          }
        }
      }
      for (const el of descendants(anchor)) {
        for (const [attr, value] of [...el.attrs]) {
          if (prefixOf(attr) === 'r:') {
            const rel = rels.get(value);
            // Charts are compared on their own; pictures and other objects by content.
            const content = rel === undefined ? '' : rel.external ? rel.target : rel.type === REL.chart ? 'chart' : this.partTree(pkg, rel.target, version);
            setAttr(el, attr, content);
          }
        }
      }
    }
    return canonical(drawing);
  }

  /** Row heights, hidden rows and outline levels incoming changed on rows the result does not take from incoming. */
  private compareRowFormats(sheet: SheetDiff, sheetName: string): void {
    const incoming = this.sheetSource(sheet, 'incoming');
    const reference = this.sheetSource(sheet, this.v.referenceVersion);
    const current = this.sheetSource(sheet, 'current');
    const toReference = this.layout(sheet, 'incoming');
    const resultSheet = this.result.sheets.find((s) => s.key === sheet.key);
    if (incoming === undefined || reference === undefined || current === undefined || toReference === undefined || resultSheet === undefined) {
      return;
    }
    const currentToReference = this.layout(sheet, 'current');
    const referenceToCurrent = new Map<number, number>();
    for (let c = 0; c < current.cells.length; c++) {
      const r = currentToReference?.rows.index(c);
      if (r !== undefined && c < (currentToReference?.rows.sourceLength ?? 0)) {
        referenceToCurrent.set(r, c);
      }
    }
    const toResult = resultLayout(sheet, resultSheet, 'incoming', incoming.cells.length, 1);
    const fingerprint = (wb: SourceWorkbook, attrs: readonly (readonly [string, string])[] | undefined): string => {
      const get = (name: string): string | undefined => attrs?.find((a) => a[0] === name)?.[1];
      return [
        get('customHeight') === '1' ? (get('ht') ?? '') : '',
        get('hidden') ?? '',
        get('outlineLevel') ?? '',
        get('collapsed') ?? '',
        get('customFormat') === '1' ? wb.styles.fingerprint(Number(get('s') ?? '0')) : '',
      ].join('|');
    };
    for (let i = 0; i < incoming.cells.length; i++) {
      const r = toReference.rows.index(i);
      if (r === undefined || i >= toReference.rows.sourceLength) {
        continue;
      }
      const mine = fingerprint(this.v.incoming, incoming.rowAttrs[i]);
      if (mine === fingerprint(this.v.reference, reference.rowAttrs[r])) {
        continue;
      }
      const c = referenceToCurrent.get(r);
      if (c !== undefined && mine === fingerprint(this.v.current, current.rowAttrs[c])) {
        continue;
      }
      const target = toResult.rows.index(i);
      const row = target === undefined ? undefined : resultSheet.rows[target];
      if (row?.kind === 'row' && row.from === 'incoming' && row.source !== 'unchanged') {
        continue;
      }
      this.report('row-format', { sheet: sheetName, cell: `${i + 1}:${i + 1}` });
      return;
    }
  }
}

/** Incoming changes outside the cell data that the merged workbook would not contain. */
export function detectIncomingChanges(sources: MergeSources, diff: WorkbookDiff, result: Extract<WorkbookResult, { kind: 'merge' }>): WriteBlocker[] {
  const incoming = sources.incoming;
  if (incoming === undefined) {
    return [];
  }
  const reference = sources.base ?? sources.current;
  return new Detector({ incoming, reference, referenceVersion: sources.base === undefined ? 'current' : 'base', current: sources.current }, diff, result).run();
}
