import {
  ARRAY_MEMBER_FORMULA,
  type SourceCell,
  type SourceSheet,
  type SourceWorkbook,
} from './reader';
import {
  buildResult,
  cellReference,
  parseRange,
  unresolvedCount,
  type CellValue,
  type MergeSession,
  type ResultRow,
  type SheetDiff,
  type SheetResult,
  type Version,
  type WorkbookDiff,
  type WorkbookResult,
} from '../engine';
import { ErrorCodes, ExcelMergeError } from '../shared/errors';
import { detectIncomingChanges } from './changes';
import { blockerKey, type WriteBlocker } from './issues';
import { AxisMap, resultLayout, type SheetLayout } from './layout';
import { CONTENT_TYPE, Package, REL, type Relationship } from './package';
import { partCopier, removePartTree, renumberVml, usedVmlBlocks } from './parts';
import { retargetFormula, retargetRef, retargetSqref, sheetPrefix, type RefResolver, type TargetSheet } from './references';
import { SharedStrings, SharedStringWriter } from './sharedStrings';
import { StyleImporter, Styles } from './styles';
import {
  childNamed,
  childrenNamed,
  cloneElement,
  decodeXml,
  descendants,
  element,
  elements,
  escapeAttr,
  escapeText,
  getAttr,
  localName,
  numberAttr,
  parseXml,
  prefixOf,
  removeChild,
  serialize,
  serializeDocument,
  setAttr,
  setText,
  textOf,
  type XmlElement,
} from './xml';

/**
 * Writes the merged workbook by patching the current workbook.
 *
 * Only parts the merge affects are rewritten: worksheets whose rows, columns or formulas change, and
 * the parts that refer to their cells (tables, drawings, notes, charts, pivot caches, defined names).
 * Every other part is copied byte for byte. Cells keep their source formatting (styles from other
 * versions are imported), strings are merged into the shared string table, references are re-targeted,
 * `calcChain.xml` is removed and Excel is told to recalculate on load.
 */

export interface MergeSources {
  readonly base: SourceWorkbook | undefined;
  readonly current: SourceWorkbook;
  readonly incoming: SourceWorkbook | undefined;
}

export interface ExpectedCell {
  readonly value: CellValue;
  readonly formula: string | undefined;
  readonly style: string;
}

export interface ExpectedSheet {
  readonly name: string;
  readonly cells: ReadonlyMap<string, ExpectedCell>;
}

export interface WriteSummary {
  readonly sheetsRewritten: readonly string[];
  readonly sheetsAdded: readonly string[];
  readonly sheetsRemoved: readonly string[];
}

export type WriteResult =
  | {
      readonly ok: true;
      readonly bytes: Uint8Array;
      readonly expected: readonly ExpectedSheet[];
      readonly summary: WriteSummary;
      /** Only in preview mode: what would block Accept Merge. The preview is written anyway. */
      readonly warnings: readonly WriteBlocker[];
    }
  | { readonly ok: false; readonly blockers: readonly WriteBlocker[] };

/**
 * `final` writes the merge result for Accept Merge: every conflict must be resolved and any blocker
 * stops the write. `preview` writes a read-only copy for Open in Excel: unresolved conflicts keep the
 * current version, and blockers are returned as warnings.
 */
export type WriteMode = 'final' | 'preview';

interface SheetPlan {
  readonly diff: SheetDiff;
  readonly result: SheetResult | undefined;
  readonly source: Partial<Record<Version, SourceSheet>>;
  readonly layouts: Partial<Record<Version, SheetLayout>>;
  /** Version whose worksheet markup the result uses. */
  readonly dom: Version;
}

const VERSIONS: readonly Version[] = ['base', 'current', 'incoming'];
const CHART_TYPES = new Set(['application/vnd.openxmlformats-officedocument.drawingml.chart+xml', 'application/vnd.ms-office.chartex+xml']);
const CALC_PR_FOLLOWERS = ['oleSize', 'customWorkbookViews', 'pivotCaches', 'smartTagPr', 'smartTagTypes', 'webPublishing', 'fileRecoveryPr', 'webPublishObjects', 'extLst'];
const FORMULA_KEEP_ATTRS = new Set(['aca', 'ca', 'bx', 'del1', 'del2', 'dt2D', 'dtr', 'r1', 'r2']);
const encoder = new TextEncoder();

function sourceWidth(sheet: SourceSheet): number {
  let width = 0;
  for (const row of sheet.cells) {
    width = Math.max(width, row.length);
  }
  return width;
}

function areaText(top: number, left: number, bottom: number, right: number): string {
  const a = cellReference({ row: top, col: left });
  const b = cellReference({ row: bottom, col: right });
  return a === b ? a : `${a}:${b}`;
}

class Writer {
  readonly blockers = new Map<string, WriteBlocker>();
  readonly plans: SheetPlan[] = [];
  private readonly byName: Record<Version, Map<string, SheetPlan>> = { base: new Map(), current: new Map(), incoming: new Map() };
  readonly pkg: Package;
  readonly styles: StyleImporter;
  readonly strings: SharedStringWriter;
  private readonly hadStrings: boolean;
  private stringRefs = 0;
  readonly expected: ExpectedSheet[] = [];
  readonly rewritten: string[] = [];
  readonly added: string[] = [];
  readonly removed: string[] = [];
  /** Output name (lower case) of every defined name and table, for missing-name checks. */
  private readonly knownNames = new Set<string>();
  private readonly knownTables = new Set<string>();
  private stable = true;

  constructor(
    readonly sources: MergeSources,
    readonly diff: WorkbookDiff,
    readonly result: Extract<WorkbookResult, { kind: 'merge' }>,
    readonly mode: WriteMode,
  ) {
    this.pkg = Package.open(sources.current.bytes);
    const current = sources.current;
    this.styles = new StyleImporter(current.stylesPart === undefined ? Styles.minimal() : Styles.parse(decodeXml(this.pkg.read(current.stylesPart), current.stylesPart), current.stylesPart));
    this.hadStrings = current.sharedStringsPart !== undefined;
    this.strings = new SharedStringWriter(
      current.sharedStringsPart === undefined ? SharedStrings.empty() : SharedStrings.parse(decodeXml(this.pkg.read(current.sharedStringsPart), current.sharedStringsPart), current.sharedStringsPart),
    );
    const resultByKey = new Map(result.sheets.map((s) => [s.key, s]));
    for (const sheet of diff.sheets) {
      const source: Partial<Record<Version, SourceSheet>> = {};
      for (const version of VERSIONS) {
        const name = sheet.names[version];
        const found = name === undefined ? undefined : sources[version]?.sheets.find((s) => s.name === name);
        if (found !== undefined) {
          source[version] = found;
        }
      }
      const sheetResult = resultByKey.get(sheet.key);
      const layouts: Partial<Record<Version, SheetLayout>> = {};
      for (const version of VERSIONS) {
        const s = source[version];
        if (s !== undefined) {
          layouts[version] = resultLayout(sheet, sheetResult, version, s.cells.length, sourceWidth(s));
        }
      }
      // Sheets in the result exist in current or incoming; a base-only sheet is never written.
      const dom: Version = source.current !== undefined ? 'current' : 'incoming';
      const plan: SheetPlan = { diff: sheet, result: sheetResult, source, layouts, dom };
      this.plans.push(plan);
      for (const version of VERSIONS) {
        const s = source[version];
        if (s !== undefined) {
          this.byName[version].set(s.name.toLowerCase(), plan);
        }
      }
      const currentLayout = layouts.current;
      if (sheetResult === undefined || sheet.names.current !== sheetResult.name || (currentLayout !== undefined && (!currentLayout.rows.identity || !currentLayout.cols.identity))) {
        this.stable = false;
      }
    }
    for (const name of current.definedNames) {
      this.knownNames.add(name.name.toLowerCase());
    }
    for (const plan of this.plans) {
      for (const table of plan.source[plan.dom]?.tables ?? []) {
        if (plan.result !== undefined) {
          this.knownTables.add(table.name.toLowerCase());
        }
      }
    }
  }

  block(blocker: WriteBlocker): void {
    this.blockers.set(blockerKey(blocker), blocker);
  }

  resolver(version: Version, own: SheetPlan | undefined): RefResolver {
    const target = (plan: SheetPlan | undefined): TargetSheet | undefined => {
      const layout = plan?.layouts[version];
      if (plan === undefined || layout === undefined) {
        return undefined;
      }
      const resultName = plan.result?.name;
      const sourceName = plan.source[version]?.name;
      return { layout, present: plan.result !== undefined, prefix: resultName !== undefined && resultName !== sourceName ? sheetPrefix(resultName) : undefined };
    };
    return {
      sheet: (name) => target(name === undefined ? own : this.byName[version].get(name.toLowerCase())),
      keepExternal: version === 'current',
      stableLayout: this.stable,
    };
  }

  /** Re-targets a formula and records blockers. Returns the new text. */
  formula(text: string, version: Version, own: SheetPlan | undefined, where: Pick<WriteBlocker, 'sheet' | 'cell' | 'part' | 'name'>): string {
    const out = retargetFormula(text, this.resolver(version, own));
    for (const issue of out.issues) {
      this.block({ code: issue, ...where });
    }
    if (version !== 'current' && !/\b(?:LET|LAMBDA)\s*\(|_xlpm\./i.test(text)) {
      for (const name of out.names) {
        if (!this.knownNames.has(name.toLowerCase())) {
          this.block({ code: 'missing-name', ...where, name });
        }
      }
      for (const table of out.tables) {
        if (!this.knownTables.has(table.toLowerCase())) {
          this.block({ code: 'missing-name', ...where, name: table });
        }
      }
    }
    return out.text;
  }

  run(): WriteResult {
    for (const blocker of this.diff.blockers) {
      this.block({ code: blocker.code, sheet: blocker.sheet, cell: blocker.cell, name: blocker.header });
    }
    for (const problem of this.result.problems) {
      this.block({ code: problem.code, sheet: problem.sheet });
    }
    for (const blocker of detectIncomingChanges(this.sources, this.diff, this.result)) {
      this.block(blocker);
    }
    this.registerIncomingNames();

    const entries = this.planEntries();
    for (const plan of this.plans) {
      if (plan.result !== undefined) {
        this.writeSheet(plan, entries);
      }
    }
    for (const plan of this.plans) {
      if (plan.result === undefined && plan.source.current !== undefined) {
        this.removeSheet(plan);
      }
    }
    this.retargetCharts();
    this.retargetPivotCaches();
    this.writeWorkbook(entries);
    this.writeStylesAndStrings();

    const blockers = [...this.blockers.values()];
    if (blockers.length > 0 && this.mode === 'final') {
      return { ok: false, blockers };
    }
    return {
      ok: true,
      bytes: this.pkg.toZip(),
      expected: this.expected,
      summary: { sheetsRewritten: this.rewritten, sheetsAdded: this.added, sheetsRemoved: this.removed },
      warnings: blockers,
    };
  }

  /** Defined names that come with sheets copied from incoming. */
  private registerIncomingNames(): void {
    const incoming = this.sources.incoming;
    if (incoming === undefined) {
      return;
    }
    for (const name of incoming.definedNames) {
      if (name.localSheetId !== undefined) {
        const entry = incoming.entries[name.localSheetId];
        const plan = entry === undefined ? undefined : this.byName.incoming.get(entry.name.toLowerCase());
        if (plan?.result !== undefined && plan.dom === 'incoming') {
          this.knownNames.add(name.name.toLowerCase());
        }
      }
    }
    for (const plan of this.plans) {
      if (plan.result !== undefined && plan.dom === 'incoming') {
        for (const table of plan.source.incoming?.tables ?? []) {
          this.knownTables.add(table.name.toLowerCase());
        }
      }
    }
  }

  // -------------------------------------------------------------------------------------------
  // Workbook sheet list
  // -------------------------------------------------------------------------------------------

  /** The output `<sheet>` list: result worksheets in result order, with current's other sheet types in place. */
  private planEntries(): OutputEntry[] {
    const current = this.sources.current;
    const sheetsElement = childNamed(current.workbookDom, 'sheets') as XmlElement;
    const currentElements = childrenNamed(sheetsElement, 'sheet');
    const out: OutputEntry[] = [];
    const usedIds = new Set(current.entries.map((e) => e.sheetId));
    const planForEntry = (index: number): SheetPlan | undefined => {
      const entry = current.entries[index];
      return entry === undefined ? undefined : this.byName.current.get(entry.name.toLowerCase());
    };
    for (const sheetResult of this.result.sheets) {
      const plan = this.plans.find((p) => p.diff.key === sheetResult.key) as SheetPlan;
      if (plan.dom === 'current') {
        const index = current.entries.findIndex((e) => e.name === plan.source.current?.name);
        const el = cloneElement(currentElements[index] as XmlElement);
        setAttr(el, 'name', sheetResult.name);
        out.push({ element: el, plan, currentIndex: index });
      } else {
        const incoming = this.sources.incoming as SourceWorkbook;
        const index = incoming.entries.findIndex((e) => e.name === plan.source.incoming?.name);
        const original = childrenNamed(childNamed(incoming.workbookDom, 'sheets') as XmlElement, 'sheet')[index] as XmlElement;
        const el = cloneElement(original);
        setAttr(el, 'name', sheetResult.name);
        let sheetId = numberAttr(el, 'sheetId', 1);
        while (usedIds.has(sheetId)) {
          sheetId++;
        }
        usedIds.add(sheetId);
        setAttr(el, 'sheetId', String(sheetId));
        out.push({ element: el, plan, currentIndex: undefined, incomingIndex: index });
      }
    }
    // Chart sheets and other non-worksheet sheets from current keep their position.
    current.entries.forEach((entry, index) => {
      if (entry.type === REL.worksheet) {
        return;
      }
      let at = 0;
      for (let previous = index - 1; previous >= 0; previous--) {
        const plan = planForEntry(previous);
        const position = out.findIndex((o) => (o.plan !== undefined && o.plan === plan) || o.currentIndex === previous);
        if (position >= 0) {
          at = position + 1;
          break;
        }
      }
      out.splice(at, 0, { element: cloneElement(currentElements[index] as XmlElement), plan: undefined, currentIndex: index });
    });
    return out;
  }

  // -------------------------------------------------------------------------------------------
  // Worksheets
  // -------------------------------------------------------------------------------------------

  private isExact(plan: SheetPlan, r: number, version: Version): boolean {
    const row = plan.result?.rows[r];
    return row?.kind === 'row' && (row.source === 'unchanged' || row.from === version) && row[version] !== undefined;
  }

  private writeSheet(plan: SheetPlan, entries: OutputEntry[]): void {
    const result = plan.result as SheetResult;
    const domVersion = plan.dom;
    const source = plan.source[domVersion] as SourceSheet;
    const layout = plan.layouts[domVersion] as SheetLayout;
    const isNew = domVersion !== 'current';
    let rewrite = isNew || !layout.rows.identity || !layout.cols.identity;
    if (!rewrite) {
      for (let r = 0; r < result.rows.length && !rewrite; r++) {
        const row = result.rows[r];
        rewrite = !(row?.kind === 'row' && this.isExact(plan, r, domVersion) && row[domVersion] === r);
      }
    }
    if (!rewrite) {
      const resolver = this.resolver(domVersion, plan);
      outer: for (const row of source.cells) {
        for (const cell of row) {
          if (cell?.f !== undefined && cell.f.text !== '') {
            const out = retargetFormula(cell.f.text, resolver);
            if (out.changed || out.issues.length > 0) {
              rewrite = true;
              break outer;
            }
          }
        }
      }
    }

    const dom = cloneElement(source.dom);
    const sheetData = findSheetData(dom);
    const where = { sheet: result.name };
    const domChanged = this.retargetDom(dom, plan, layout, domVersion, where);
    rewrite ||= domChanged;

    if (!rewrite) {
      this.expected.push({ name: result.name, cells: this.expectedFromSource(source, domVersion) });
      this.stringRefs += source.sharedStringRefs;
      return;
    }

    const built = this.buildSheetData(plan, result, domVersion);
    const dimension = childNamed(dom, 'dimension');
    if (dimension !== undefined) {
      setAttr(dimension, 'ref', built.dimension);
    }
    if (!layout.cols.identity || isNew) {
      this.rebuildColumns(dom, plan, result, domVersion);
    }
    const xml = serializeDocument(dom, (el) => (el === sheetData ? built.xml : undefined));
    this.expected.push({ name: result.name, cells: built.expected });
    this.stringRefs += built.stringRefs;

    if (isNew) {
      this.copySheet(plan, entries, xml);
      this.added.push(result.name);
    } else {
      this.pkg.write(source.part, xml);
      this.rewritten.push(result.name);
      this.updateRelatedParts(plan, layout);
    }
  }

  private expectedFromSource(source: SourceSheet, version: Version): Map<string, ExpectedCell> {
    const cells = new Map<string, ExpectedCell>();
    const styles = (this.sources[version] as SourceWorkbook).styles;
    for (const row of source.cells) {
      for (const cell of row) {
        if (cell !== null) {
          cells.set(cellReference(cell), { value: cell.value, formula: cell.formula, style: styles.fingerprint(cell.s) });
        }
      }
    }
    return cells;
  }

  private buildSheetData(plan: SheetPlan, result: SheetResult, domVersion: Version): { xml: string; expected: Map<string, ExpectedCell>; stringRefs: number; dimension: string } {
    const expected = new Map<string, ExpectedCell>();
    const parts: string[] = [];
    let stringRefs = 0;
    let top = Infinity;
    let left = Infinity;
    let bottom = -1;
    let right = -1;
    const domSource = plan.source[domVersion] as SourceSheet;
    const domLayout = plan.layouts[domVersion] as SheetLayout;
    const engineWidth = plan.diff.columns.filter((c) => c[domVersion] !== undefined).length;
    const prefix = prefixOf(domSource.dom.name);
    const sheetName = result.name;
    this.checkPivotAreas(plan, domVersion);
    this.checkArrayAreas(plan);

    result.rows.forEach((entry, r) => {
      // Final writes refuse unresolved conflicts and previews keep current rows, so there are no placeholders.
      const row = entry as ResultRow;
      const attrVersion: Version = row.source === 'unchanged' ? domVersion : row.from;
      const attrIndex = row[attrVersion];
      const attrSheet = plan.source[attrVersion];
      const cells: { col: number; xml: string }[] = [];
      const emit = (cell: SourceCell, version: Version, col: number): void => {
        const out = this.cellXml(cell, version, plan, r, col, sheetName, prefix);
        cells.push({ col, xml: out.xml });
        expected.set(cellReference({ row: r, col }), out.expected);
        if (out.sharedString) {
          stringRefs++;
        }
      };
      for (let c = 0; c < result.columns.length; c++) {
        const at = result.cellSource(r, c);
        const cell = at === undefined ? undefined : plan.source[at.version]?.cells[at.row]?.[at.col];
        if (cell !== undefined && cell !== null && at !== undefined) {
          emit(cell, at.version, c);
        }
      }
      if (this.isExact(plan, r, domVersion)) {
        const sourceRow = domSource.cells[row[domVersion] as number] ?? [];
        for (let col = engineWidth; col < sourceRow.length; col++) {
          const cell = sourceRow[col];
          const target = domLayout.cols.index(col);
          if (cell !== null && cell !== undefined && target !== undefined) {
            emit(cell, domVersion, target);
          }
        }
      }
      cells.sort((a, b) => a.col - b.col);
      let attrs = attrIndex === undefined ? undefined : attrSheet?.rowAttrs[attrIndex];
      if (attrs !== undefined && attrVersion !== 'current') {
        attrs = attrs.map(([name, value]) => (name === 's' ? [name, String(this.importStyle(attrVersion, Number(value)))] : [name, value]));
      }
      if (cells.length === 0 && attrs === undefined) {
        return;
      }
      top = Math.min(top, r);
      bottom = Math.max(bottom, r);
      if (cells.length > 0) {
        left = Math.min(left, (cells[0] as { col: number }).col);
        right = Math.max(right, (cells[cells.length - 1] as { col: number }).col);
      }
      parts.push(`<${prefix}row r="${r + 1}"${(attrs ?? []).map(([n, v]) => ` ${n}="${escapeAttr(v)}"`).join('')}${cells.length === 0 ? '/>' : `>${cells.map((c) => c.xml).join('')}</${prefix}row>`}`);
    });
    const dimension = bottom < 0 || right < 0 ? 'A1' : areaText(top, left, bottom, right);
    const xml = parts.length === 0 ? `<${prefix}sheetData/>` : `<${prefix}sheetData>${parts.join('')}</${prefix}sheetData>`;
    return { xml, expected, stringRefs, dimension };
  }

  private importStyle(version: Version, index: number): number {
    return this.styles.importXf((this.sources[version] as SourceWorkbook).styles, index);
  }

  private cellXml(cell: SourceCell, version: Version, plan: SheetPlan, r: number, c: number, sheetName: string, prefix: string): { xml: string; expected: ExpectedCell; sharedString: boolean } {
    const workbook = this.sources[version] as SourceWorkbook;
    const ref = cellReference({ row: r, col: c });
    const where = { sheet: sheetName, cell: ref };
    const style = version === 'current' ? cell.s : this.importStyle(version, cell.s);
    let attrs = ` r="${ref}"`;
    if (style !== 0) {
      attrs += ` s="${style}"`;
    }
    let v = cell.v;
    let sharedString = false;
    if (cell.t !== undefined) {
      attrs += ` t="${escapeAttr(cell.t)}"`;
      if (cell.t === 's') {
        const si = workbook.sharedStrings?.items[Number(cell.v)];
        if (si !== undefined) {
          v = String(this.strings.add(si));
          sharedString = true;
        }
      }
    }
    for (const [name, value] of cell.attrs) {
      if ((name === 'cm' || name === 'vm') && version !== 'current') {
        this.block({ code: 'unsupported-cell-metadata', ...where });
      }
      attrs += ` ${name}="${escapeAttr(value)}"`;
    }
    let body = '';
    let formula: string | undefined = cell.formula;
    const f = cell.f;
    if (f !== undefined) {
      const kept = f.attrs.filter(([name]) => FORMULA_KEEP_ATTRS.has(name));
      if (f.type === 'normal' || f.type === 'shared') {
        formula = this.formula(cell.formula ?? f.text, version, plan, where);
        body += `<${prefix}f${attrText(kept)}>${escapeText(formula)}</${prefix}f>`;
      } else {
        const layout = plan.layouts[version] as SheetLayout;
        let refAttr = f.ref;
        if (f.ref !== undefined) {
          const mapped = retargetRef(f.ref, layout);
          if (mapped.text === undefined) {
            this.block({ code: 'array-formula-split', ...where });
          } else {
            refAttr = mapped.text;
          }
        }
        if (f.type === 'array') {
          formula = f.text === '' ? f.text : this.formula(f.text, version, plan, where);
          body += `<${prefix}f t="array"${refAttr === undefined ? '' : ` ref="${escapeAttr(refAttr)}"`}${attrText(kept)}>${escapeText(formula)}</${prefix}f>`;
        } else {
          const point = (name: string): string | undefined => {
            const value = kept.find((a) => a[0] === name)?.[1];
            return value === undefined ? undefined : (retargetRef(value, layout).text ?? value);
          };
          const r1 = point('r1');
          const r2 = point('r2');
          const others = kept.filter(([name]) => name !== 'r1' && name !== 'r2');
          const extra = [...others, ...(r1 === undefined ? [] : [['r1', r1] as [string, string]]), ...(r2 === undefined ? [] : [['r2', r2] as [string, string]])];
          formula = `TABLE(${r1 ?? ''},${r2 ?? ''})`;
          body += `<${prefix}f t="dataTable"${refAttr === undefined ? '' : ` ref="${escapeAttr(refAttr)}"`}${attrText(extra)}>${escapeText(f.text)}</${prefix}f>`;
        }
      }
    }
    if (v !== undefined) {
      body += `<${prefix}v>${escapeText(v)}</${prefix}v>`;
    }
    if (cell.is !== undefined) {
      body += serialize(cell.is);
    }
    for (const extra of cell.extra) {
      body += serialize(extra);
    }
    const expected: ExpectedCell = { value: cell.value, formula: formula === ARRAY_MEMBER_FORMULA || f !== undefined ? formula : cell.formula, style: workbook.styles.fingerprint(cell.s) };
    return { xml: body === '' ? `<${prefix}c${attrs}/>` : `<${prefix}c${attrs}>${body}</${prefix}c>`, expected, sharedString };
  }

  /** Pivot table output must not be overwritten by rows from another version, nor resized. */
  private checkPivotAreas(plan: SheetPlan, domVersion: Version): void {
    for (const version of VERSIONS) {
      const sheet = plan.source[version];
      const layout = plan.layouts[version];
      if (sheet === undefined || layout === undefined) {
        continue;
      }
      for (const area of sheet.pivotAreas) {
        const rows = layout.rows.span(area.top, area.bottom);
        const cols = layout.cols.span(area.left, area.right);
        let ok = version === domVersion && rows !== undefined && cols !== undefined && rows[1] - rows[0] === area.bottom - area.top && cols[1] - cols[0] === area.right - area.left;
        for (let r = area.top; ok && r <= area.bottom; r++) {
          const target = layout.rows.index(r);
          ok = target !== undefined && this.isExact(plan, target, version);
        }
        if (!ok) {
          if (version !== domVersion && !this.rowsOfVersionUsed(plan, version, area.top, area.bottom)) {
            continue;
          }
          this.block({ code: 'pivot-area-changed', sheet: plan.result?.name ?? sheet.name, cell: areaText(area.top, area.left, area.bottom, area.right) });
        }
      }
    }
  }

  /** Whether the result takes any of `version`'s rows `[top, bottom]`. */
  private rowsOfVersionUsed(plan: SheetPlan, version: Version, top: number, bottom: number): boolean {
    return (plan.result?.rows ?? []).some((row) => row.kind === 'row' && row.from === version && row.source !== 'unchanged' && (row[version] ?? -1) >= top && (row[version] ?? -1) <= bottom);
  }

  /** Array formulas and data tables must move as one block from one version. */
  private checkArrayAreas(plan: SheetPlan): void {
    for (const version of VERSIONS) {
      const sheet = plan.source[version];
      const layout = plan.layouts[version];
      if (sheet === undefined || layout === undefined) {
        continue;
      }
      for (const area of sheet.arrayAreas) {
        if (!this.rowsOfVersionUsed(plan, version, area.top, area.bottom) && version !== plan.dom) {
          continue;
        }
        const rows = layout.rows.span(area.top, area.bottom);
        const cols = layout.cols.span(area.left, area.right);
        let ok = rows !== undefined && cols !== undefined && rows[1] - rows[0] === area.bottom - area.top && cols[1] - cols[0] === area.right - area.left;
        for (let r = area.top; ok && r <= area.bottom; r++) {
          const target = layout.rows.index(r);
          ok = target !== undefined && this.isExact(plan, target, version);
        }
        if (!ok) {
          this.block({ code: 'array-formula-split', sheet: plan.result?.name ?? sheet.name, cell: areaText(area.top, area.left, area.bottom, area.right) });
        }
      }
    }
  }

  /** Rebuilds `<cols>` for the result's column layout, taking each column's format from the version it comes from. */
  private rebuildColumns(dom: XmlElement, plan: SheetPlan, result: SheetResult, domVersion: Version): void {
    const specs = new Map<Version, Map<number, [string, string][]>>();
    const specFor = (version: Version): Map<number, [string, string][]> => {
      let map = specs.get(version);
      if (map === undefined) {
        map = new Map();
        const cols = plan.source[version] === undefined ? undefined : childNamed(plan.source[version].dom, 'cols');
        for (const col of cols === undefined ? [] : childrenNamed(cols, 'col')) {
          const min = numberAttr(col, 'min', 1) - 1;
          const max = numberAttr(col, 'max', 1) - 1;
          const attrs = col.attrs.filter(([n]) => n !== 'min' && n !== 'max').map(([n, v]): [string, string] => (n === 'style' && version !== 'current' ? [n, String(this.importStyle(version, Number(v)))] : [n, v]));
          for (let c = min; c <= max && c < 16_384; c++) {
            map.set(c, attrs);
          }
        }
        specs.set(version, map);
      }
      return map;
    };
    const target = new Map<number, [string, string][]>();
    result.columns.forEach((column, c) => {
      const version: Version = column[domVersion] !== undefined ? domVersion : column.current !== undefined ? 'current' : column.incoming !== undefined ? 'incoming' : 'base';
      const index = column[version];
      const attrs = index === undefined ? undefined : specFor(version).get(index);
      if (attrs !== undefined) {
        target.set(c, attrs);
      }
    });
    const layout = plan.layouts[domVersion] as SheetLayout;
    const engineWidth = plan.diff.columns.filter((c) => c[domVersion] !== undefined).length;
    for (const [c, attrs] of specFor(domVersion)) {
      if (c >= engineWidth) {
        const mapped = layout.cols.index(c);
        if (mapped !== undefined) {
          target.set(mapped, attrs);
        }
      }
    }
    const prefix = prefixOf(dom.name);
    const sorted = [...target.entries()].sort((a, b) => a[0] - b[0]);
    const out: XmlElement[] = [];
    for (const [c, attrs] of sorted) {
      const last = out[out.length - 1];
      const same = last !== undefined && Number(getAttr(last, 'max')) === c && JSON.stringify(last.attrs.slice(2)) === JSON.stringify(attrs);
      if (same) {
        setAttr(last, 'max', String(c + 1));
      } else {
        out.push(element(`${prefix}col`, [['min', String(c + 1)], ['max', String(c + 1)], ...attrs.map(([n, v]): [string, string] => [n, v])]));
      }
    }
    const existing = childNamed(dom, 'cols');
    if (out.length === 0) {
      if (existing !== undefined) {
        removeChild(dom, existing);
      }
      return;
    }
    const cols = existing ?? element(`${prefix}cols`);
    cols.children = out;
    if (existing === undefined) {
      const index = dom.children.findIndex((c) => c.kind === 'element' && localName(c.name) === 'sheetData');
      dom.children.splice(index, 0, cols);
    }
  }

  /** Re-targets references in the worksheet markup around the cell data. Returns whether anything changed. */
  private retargetDom(dom: XmlElement, plan: SheetPlan, layout: SheetLayout, version: Version, where: { sheet: string }): boolean {
    let changed = false;
    const moved = !layout.rows.identity || !layout.cols.identity;
    const ref = (el: XmlElement, attr: string, onRemoved: () => void): void => {
      const value = getAttr(el, attr);
      if (value === undefined) {
        return;
      }
      const mapped = retargetRef(value, layout);
      if (mapped.text === undefined) {
        onRemoved();
      } else if (mapped.changed) {
        setAttr(el, attr, mapped.text);
        changed = true;
      }
    };
    const sqref = (el: XmlElement, attr: string): boolean => {
      const value = getAttr(el, attr);
      if (value === undefined) {
        return true;
      }
      const mapped = retargetSqref(value, layout);
      if (mapped.changed) {
        changed = true;
        if (mapped.text === undefined) {
          return false;
        }
        setAttr(el, attr, mapped.text);
      }
      return true;
    };
    const formulaText = (el: XmlElement, cell: string | undefined): void => {
      const text = textOf(el);
      if (text === '') {
        return;
      }
      const next = this.formula(text, version, plan, { ...where, cell });
      if (next !== text) {
        setText(el, next);
        changed = true;
      }
    };
    const firstCell = (value: string | undefined): string | undefined => value?.trim().split(/\s+/)[0]?.split(':')[0];

    for (const child of [...elements(dom)]) {
      const local = localName(child.name);
      switch (local) {
        case 'sheetViews':
          for (const view of childrenNamed(child, 'sheetView')) {
            ref(view, 'topLeftCell', () => { setAttr(view, 'topLeftCell', undefined); });
            for (const pane of childrenNamed(view, 'pane')) {
              ref(pane, 'topLeftCell', () => { setAttr(pane, 'topLeftCell', undefined); });
            }
            for (const selection of childrenNamed(view, 'selection')) {
              ref(selection, 'activeCell', () => { setAttr(selection, 'activeCell', undefined); });
              if (!sqref(selection, 'sqref')) {
                setAttr(selection, 'sqref', getAttr(selection, 'activeCell') ?? 'A1');
              }
            }
          }
          break;
        case 'mergeCells': {
          for (const merge of childrenNamed(child, 'mergeCell')) {
            const value = getAttr(merge, 'ref') ?? '';
            const mapped = retargetRef(value, layout);
            if (mapped.text === undefined) {
              removeChild(child, merge);
              changed = true;
            } else if (mapped.changed) {
              if (areaSize(value) !== areaSize(mapped.text)) {
                this.block({ code: 'merged-cells-split', ...where, cell: value });
              }
              setAttr(merge, 'ref', mapped.text);
              changed = true;
            }
          }
          const count = childrenNamed(child, 'mergeCell').length;
          if (count === 0) {
            removeChild(dom, child);
          } else {
            setAttr(child, 'count', String(count));
          }
          break;
        }
        case 'conditionalFormatting': {
          const cell = firstCell(getAttr(child, 'sqref'));
          if (!sqref(child, 'sqref')) {
            removeChild(dom, child);
            break;
          }
          for (const rule of childrenNamed(child, 'cfRule')) {
            for (const f of childrenNamed(rule, 'formula')) {
              formulaText(f, cell);
            }
          }
          break;
        }
        case 'dataValidations': {
          for (const dv of childrenNamed(child, 'dataValidation')) {
            const cell = firstCell(getAttr(dv, 'sqref'));
            if (!sqref(dv, 'sqref')) {
              removeChild(child, dv);
              continue;
            }
            for (const f of [...childrenNamed(dv, 'formula1'), ...childrenNamed(dv, 'formula2')]) {
              formulaText(f, cell);
            }
          }
          const count = childrenNamed(child, 'dataValidation').length;
          if (count === 0) {
            removeChild(dom, child);
          } else {
            setAttr(child, 'count', String(count));
          }
          break;
        }
        case 'hyperlinks':
          for (const link of childrenNamed(child, 'hyperlink')) {
            const cell = getAttr(link, 'ref');
            ref(link, 'ref', () => { this.block({ code: 'hyperlink-removed', ...where, cell }); });
            const location = getAttr(link, 'location');
            if (location !== undefined) {
              const next = this.formula(location, version, plan, { ...where, cell });
              if (next !== location) {
                setAttr(link, 'location', next);
                changed = true;
              }
            }
          }
          break;
        case 'autoFilter':
          changed = this.retargetAutoFilter(dom, child, layout, where) || changed;
          break;
        case 'sortState':
          ref(child, 'ref', () => { removeChild(dom, child); });
          for (const condition of childrenNamed(child, 'sortCondition')) {
            ref(condition, 'ref', () => { removeChild(child, condition); });
          }
          break;
        case 'rowBreaks':
        case 'colBreaks': {
          const axis = local === 'rowBreaks' ? layout.rows : layout.cols;
          for (const brk of childrenNamed(child, 'brk')) {
            const id = numberAttr(brk, 'id');
            const mapped = axis.index(id);
            if (mapped === undefined) {
              removeChild(child, brk);
              changed = true;
            } else if (mapped !== id) {
              setAttr(brk, 'id', String(mapped));
              changed = true;
            }
          }
          const count = childrenNamed(child, 'brk').length;
          setAttr(child, 'count', String(count));
          if (getAttr(child, 'manualBreakCount') !== undefined) {
            setAttr(child, 'manualBreakCount', String(childrenNamed(child, 'brk').filter((b) => getAttr(b, 'man') === '1').length));
          }
          if (count === 0) {
            removeChild(dom, child);
          }
          break;
        }
        case 'protectedRanges':
          for (const range of childrenNamed(child, 'protectedRange')) {
            if (!sqref(range, 'sqref')) {
              removeChild(child, range);
            }
          }
          break;
        case 'ignoredErrors':
          for (const item of childrenNamed(child, 'ignoredError')) {
            if (!sqref(item, 'sqref')) {
              removeChild(child, item);
            }
          }
          if (childrenNamed(child, 'ignoredError').length === 0) {
            removeChild(dom, child);
          }
          break;
        case 'cellWatches':
          for (const watch of childrenNamed(child, 'cellWatch')) {
            ref(watch, 'r', () => { removeChild(child, watch); });
          }
          break;
        case 'dataConsolidate':
        case 'scenarios':
        case 'smartTags':
        case 'oleObjects':
        case 'controls':
          if (moved) {
            this.block({ code: 'unsupported-part', ...where, part: local });
          }
          break;
        case 'extLst':
          for (const el of descendants(child)) {
            const name = localName(el.name);
            if (name === 'sqref' && el !== child) {
              const mapped = retargetSqref(textOf(el), layout);
              if (mapped.changed) {
                changed = true;
                if (mapped.text === undefined) {
                  this.block({ code: 'reference-removed', ...where, part: 'extLst' });
                } else {
                  setText(el, mapped.text);
                }
              }
            } else if (name === 'f' && prefixOf(el.name) !== prefixOf(dom.name)) {
              formulaText(el, undefined);
            }
          }
          break;
        default:
          break;
      }
    }
    return changed;
  }

  private retargetAutoFilter(parent: XmlElement, filter: XmlElement, layout: SheetLayout, where: { sheet?: string; part?: string }): boolean {
    const value = getAttr(filter, 'ref') ?? '';
    const mapped = retargetRef(value, layout);
    const from = parseRange(value);
    const to = mapped.text === undefined ? undefined : parseRange(mapped.text);
    if (from === undefined || to === undefined) {
      removeChild(parent, filter);
      return true;
    }
    let changed = mapped.changed;
    for (const column of childrenNamed(filter, 'filterColumn')) {
      const id = numberAttr(column, 'colId');
      const target = layout.cols.index(from.from.col + id);
      if (target === undefined) {
        this.block({ code: 'reference-removed', ...where, cell: value });
        continue;
      }
      if (target - to.from.col !== id) {
        setAttr(column, 'colId', String(target - to.from.col));
        changed = true;
      }
    }
    for (const sort of childrenNamed(filter, 'sortState')) {
      for (const el of [sort, ...childrenNamed(sort, 'sortCondition')]) {
        const m = retargetRef(getAttr(el, 'ref') ?? '', layout);
        if (m.text !== undefined && m.changed) {
          setAttr(el, 'ref', m.text);
          changed = true;
        }
      }
    }
    if (mapped.changed) {
      setAttr(filter, 'ref', mapped.text);
    }
    return changed;
  }

  /** Tables, drawings, notes and pivot tables of a current sheet whose layout changed. */
  private updateRelatedParts(plan: SheetPlan, layout: SheetLayout): void {
    const source = plan.source.current as SourceSheet;
    const sheet = plan.result?.name ?? source.name;
    const moved = !layout.rows.identity || !layout.cols.identity;
    for (const rel of source.rels) {
      if (rel.external || !this.pkg.has(rel.target)) {
        continue;
      }
      switch (rel.type) {
        case REL.table:
          this.updateTable(plan, rel.target, layout, sheet);
          break;
        case REL.drawing:
          if (moved) {
            this.updateDrawing(rel.target, layout);
          }
          break;
        case REL.comments:
          if (moved) {
            this.updateComments(plan, rel.target, layout, sheet);
          }
          break;
        case REL.threadedComment:
          if (moved) {
            this.block({ code: 'threaded-comments-moved', sheet });
          }
          break;
        default:
          break;
      }
    }
    this.updatePivotLocations(plan, layout);
  }

  private updatePivotLocations(plan: SheetPlan, layout: SheetLayout): void {
    const source = plan.source.current;
    for (const rel of source?.rels ?? []) {
      if (rel.type !== REL.pivotTable || rel.external || !this.pkg.has(rel.target)) {
        continue;
      }
      const pivot = this.pkg.xml(rel.target);
      const location = childNamed(pivot, 'location');
      const value = location === undefined ? undefined : getAttr(location, 'ref');
      if (location === undefined || value === undefined) {
        continue;
      }
      const mapped = retargetRef(value, layout);
      if (mapped.text !== undefined && mapped.changed) {
        setAttr(location, 'ref', mapped.text);
        this.pkg.write(rel.target, serializeDocument(pivot));
      }
    }
  }

  private updateTable(plan: SheetPlan, part: string, layout: SheetLayout, sheet: string): void {
    const table = this.pkg.xml(part);
    const value = getAttr(table, 'ref') ?? '';
    const mapped = retargetRef(value, layout);
    const name = tableName(table);
    const headerRows = numberAttr(table, 'headerRowCount', 1);
    const top = /\d+/.exec(value)?.[0];
    const headerRow = top === undefined ? 0 : Number(top) - 1;
    const headerTarget = layout.rows.index(headerRow);
    const columnsKept = mapped.text !== undefined && areaSize(value)?.split(':')[1] === areaSize(mapped.text)?.split(':')[1];
    if (mapped.text === undefined || !columnsKept || (headerRows > 0 && (headerTarget === undefined || !this.isExact(plan, headerTarget, 'current')))) {
      this.block({ code: 'table-changed', sheet, name });
      return;
    }
    if (!mapped.changed) {
      return;
    }
    setAttr(table, 'ref', mapped.text);
    const filter = childNamed(table, 'autoFilter');
    if (filter !== undefined) {
      this.retargetAutoFilter(table, filter, layout, { sheet, part });
    }
    this.pkg.write(part, serializeDocument(table));
  }

  private updateDrawing(part: string, layout: SheetLayout): void {
    const drawing = this.pkg.xml(part);
    let changed = false;
    // A removed anchor row moves to the next surviving row; past the end, it keeps its offset.
    const anchorIndex = (axis: AxisMap, i: number): number => axis.index(i) ?? axis.span(i, axis.max - 1)?.[0] ?? axis.targetLength;
    for (const anchor of elements(drawing)) {
      const kind = localName(anchor.name);
      if ((kind !== 'twoCellAnchor' && kind !== 'oneCellAnchor') || getAttr(anchor, 'editAs') === 'absolute') {
        continue;
      }
      for (const marker of [childNamed(anchor, 'from'), childNamed(anchor, 'to')]) {
        if (marker === undefined) {
          continue;
        }
        for (const [name, axis] of [['row', layout.rows], ['col', layout.cols]] as const) {
          const el = childNamed(marker, name);
          if (el === undefined) {
            continue;
          }
          const current = Number(textOf(el));
          const next = anchorIndex(axis, current);
          if (next !== current) {
            setText(el, String(next));
            changed = true;
          }
        }
      }
    }
    if (changed) {
      this.pkg.write(part, serializeDocument(drawing));
    }
  }

  private updateComments(plan: SheetPlan, part: string, layout: SheetLayout, sheet: string): void {
    const comments = this.pkg.xml(part);
    const list = childNamed(comments, 'commentList');
    const moves = new Map<string, { row: number; col: number; dRow: number; dCol: number }>();
    let changed = false;
    for (const comment of list === undefined ? [] : childrenNamed(list, 'comment')) {
      const value = getAttr(comment, 'ref') ?? '';
      const mapped = retargetRef(value, layout);
      if (mapped.text === undefined) {
        this.block({ code: 'note-removed', sheet, cell: value });
        continue;
      }
      if (mapped.changed) {
        const from = parseRange(value)?.from;
        const to = parseRange(mapped.text)?.from;
        if (from !== undefined && to !== undefined) {
          moves.set(`${from.row},${from.col}`, { row: to.row, col: to.col, dRow: to.row - from.row, dCol: to.col - from.col });
        }
        setAttr(comment, 'ref', mapped.text);
        changed = true;
      }
    }
    if (!changed) {
      return;
    }
    this.pkg.write(part, serializeDocument(comments));
    const vmlRel = (plan.source.current as SourceSheet).rels.find((r) => r.type === REL.vmlDrawing && !r.external);
    if (vmlRel === undefined || !this.pkg.has(vmlRel.target)) {
      return;
    }
    const vml = new TextDecoder().decode(this.pkg.read(vmlRel.target));
    const updated = vml.replace(/<x:ClientData\b[\s\S]*?<\/x:ClientData>/g, (data) => {
      const row = /<x:Row>(\d+)<\/x:Row>/.exec(data)?.[1];
      const col = /<x:Column>(\d+)<\/x:Column>/.exec(data)?.[1];
      const move = row === undefined || col === undefined ? undefined : moves.get(`${row},${col}`);
      if (move === undefined) {
        return data;
      }
      return data
        .replace(/<x:Row>\d+<\/x:Row>/, `<x:Row>${move.row}</x:Row>`)
        .replace(/<x:Column>\d+<\/x:Column>/, `<x:Column>${move.col}</x:Column>`)
        .replace(/<x:Anchor>([^<]*)<\/x:Anchor>/, (_m, anchor: string) => {
          const values = anchor.split(',').map((v) => Number(v.trim()));
          if (values.length !== 8 || values.some((v) => !Number.isFinite(v))) {
            return _m;
          }
          const [lc, lo, tr, to, rc, ro, br, bo] = values as [number, number, number, number, number, number, number, number];
          return `<x:Anchor>${[lc + move.dCol, lo, tr + move.dRow, to, rc + move.dCol, ro, br + move.dRow, bo].join(', ')}</x:Anchor>`;
        });
    });
    if (updated !== vml) {
      this.pkg.write(vmlRel.target, updated);
    }
  }


  /** Adds a sheet that only incoming has: its worksheet, tables, drawings and notes. */
  private copySheet(plan: SheetPlan, entries: OutputEntry[], xml: string): void {
    const incoming = this.sources.incoming as SourceWorkbook;
    const source = plan.source.incoming as SourceSheet;
    const name = plan.result?.name ?? source.name;
    const part = this.pkg.freeName('xl/worksheets/sheet{n}.xml');
    this.pkg.write(part, xml, CONTENT_TYPE.worksheet);
    const usedBlocks = usedVmlBlocks(this.pkg);
    const tableNames = new Set<string>();
    for (const p of this.pkg.parts()) {
      if (this.pkg.contentType(p) === 'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml') {
        const t = this.pkg.xml(p);
        tableNames.add(tableName(t).toLowerCase());
      }
    }
    let nextTableId = 1;
    for (const p of this.pkg.parts()) {
      if (this.pkg.contentType(p) === 'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml') {
        nextTableId = Math.max(nextTableId, numberAttr(this.pkg.xml(p), 'id') + 1);
      }
    }
    const copier = partCopier(incoming.pkg, this.pkg, (from, data, contentType) => {
      if (contentType !== undefined && CHART_TYPES.has(contentType)) {
        const chart = parseXml(decodeXml(data, from), from);
        if (this.retargetChartXml(chart, 'incoming', from)) {
          return encoder.encode(serializeDocument(chart));
        }
        return data;
      }
      if (contentType === 'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml') {
        const table = parseXml(decodeXml(data, from), from);
        if (tableNames.has(tableName(table).toLowerCase())) {
          this.block({ code: 'table-name-conflict', sheet: name, name: tableName(table) });
        }
        setAttr(table, 'id', String(nextTableId++));
        return encoder.encode(serializeDocument(table));
      }
      if (from.toLowerCase().endsWith('.vml')) {
        return encoder.encode(renumberVml(new TextDecoder().decode(data), usedBlocks));
      }
      return data;
    });
    const rels: Relationship[] = [];
    for (const rel of source.rels) {
      if (rel.external) {
        rels.push(rel);
        continue;
      }
      if (rel.type === REL.pivotTable || rel.type === REL.threadedComment) {
        this.block({ code: 'unsupported-part', sheet: name, part: rel.type === REL.pivotTable ? 'pivot table' : 'threaded comments' });
        continue;
      }
      if (!incoming.pkg.has(rel.target)) {
        continue;
      }
      const copied = copier.copy(rel.target);
      rels.push({ ...rel, target: copied });
    }
    if (rels.length > 0) {
      this.pkg.setRels(part, rels);
    }
    const relId = this.pkg.addRel(this.sources.current.workbookPart, REL.worksheet, part);
    const entry = entries.find((e) => e.plan === plan) as OutputEntry;
    setAttr(entry.element, entry.element.attrs.find((a) => localName(a[0]) === 'id')?.[0] ?? 'r:id', relId);
  }

  private removeSheet(plan: SheetPlan): void {
    const source = plan.source.current as SourceSheet;
    if (source.rels.some((r) => r.type === REL.pivotTable)) {
      this.block({ code: 'unsupported-part', sheet: source.name, part: 'pivot table' });
    }
    removePartTree(this.pkg, source.part);
    const workbookPart = this.sources.current.workbookPart;
    this.pkg.setRels(
      workbookPart,
      this.pkg.rels(workbookPart).filter((r) => r.id !== source.relId),
    );
    this.removed.push(source.name);
  }

  // -------------------------------------------------------------------------------------------
  // Charts and pivot caches
  // -------------------------------------------------------------------------------------------

  /** Re-targets the series references (`c:f`) of a chart. Returns whether anything changed. */
  private retargetChartXml(chart: XmlElement, version: Version, part: string): boolean {
    let changed = false;
    for (const el of descendants(chart)) {
      if (localName(el.name) === 'f' && el !== chart) {
        const text = textOf(el);
        if (text === '') {
          continue;
        }
        // Series references may be a parenthesised union: (Sheet1!$A$1,Sheet1!$A$3).
        const next = this.formula(text, version, undefined, { part });
        if (next !== text) {
          setText(el, next);
          changed = true;
        }
      }
    }
    return changed;
  }

  private retargetCharts(): void {
    for (const part of this.pkg.parts()) {
      const type = this.pkg.contentType(part);
      if (type === undefined || !CHART_TYPES.has(type) || !this.sources.current.pkg.has(part)) {
        continue;
      }
      const chart = this.pkg.xml(part);
      if (this.retargetChartXml(chart, 'current', part)) {
        this.pkg.write(part, serializeDocument(chart));
      }
    }
  }

  private retargetPivotCaches(): void {
    const workbookPart = this.sources.current.workbookPart;
    for (const rel of this.pkg.related(workbookPart, REL.pivotCacheDefinition)) {
      if (!this.pkg.has(rel.target)) {
        continue;
      }
      const definition = this.pkg.xml(rel.target);
      const source = childNamed(childNamed(definition, 'cacheSource') ?? definition, 'worksheetSource');
      if (source === undefined) {
        continue;
      }
      const sheetName = getAttr(source, 'sheet');
      const ref = getAttr(source, 'ref');
      let changed = false;
      if (sheetName !== undefined) {
        const plan = this.byName.current.get(sheetName.toLowerCase());
        if (plan?.result === undefined) {
          this.block({ code: 'sheet-removed', part: rel.target, sheet: sheetName });
          continue;
        }
        if (plan.result.name !== sheetName) {
          setAttr(source, 'sheet', plan.result.name);
          changed = true;
        }
        const layout = plan.layouts.current as SheetLayout;
        if (ref !== undefined) {
          const mapped = retargetRef(ref, layout);
          if (mapped.text === undefined) {
            this.block({ code: 'reference-removed', part: rel.target, sheet: sheetName, cell: ref });
          } else if (mapped.changed) {
            setAttr(source, 'ref', mapped.text);
            changed = true;
          }
        }
        changed ||= this.rewritten.includes(plan.result.name);
      } else {
        changed = this.rewritten.length > 0;
      }
      if (changed) {
        setAttr(definition, 'refreshOnLoad', '1');
        this.pkg.write(rel.target, serializeDocument(definition));
      }
    }
  }

  // -------------------------------------------------------------------------------------------
  // Workbook part, styles and strings
  // -------------------------------------------------------------------------------------------

  private writeWorkbook(entries: OutputEntry[]): void {
    const current = this.sources.current;
    const dom = cloneElement(current.workbookDom);
    const prefix = prefixOf(dom.name);
    const sheets = childNamed(dom, 'sheets') as XmlElement;
    sheets.children = entries.map((e) => e.element);

    // Defined names: re-target, re-index local names, drop names of removed sheets, add names of copied sheets.
    const outputIndexOfCurrent = new Map<number, number>();
    const outputIndexOfIncoming = new Map<number, number>();
    entries.forEach((e, i) => {
      if (e.currentIndex !== undefined) {
        outputIndexOfCurrent.set(e.currentIndex, i);
      }
      if (e.incomingIndex !== undefined) {
        outputIndexOfIncoming.set(e.incomingIndex, i);
      }
    });
    const names: XmlElement[] = [];
    for (const name of current.definedNames) {
      const el = cloneElement(name.element);
      let own: SheetPlan | undefined;
      if (name.localSheetId !== undefined) {
        const index = outputIndexOfCurrent.get(name.localSheetId);
        if (index === undefined) {
          continue;
        }
        setAttr(el, 'localSheetId', String(index));
        own = entries[index]?.plan;
      }
      setText(el, this.formula(name.formula, 'current', own, { name: name.name }));
      names.push(el);
    }
    for (const name of this.sources.incoming?.definedNames ?? []) {
      if (name.localSheetId === undefined) {
        continue;
      }
      const index = outputIndexOfIncoming.get(name.localSheetId);
      const plan = index === undefined ? undefined : entries[index]?.plan;
      if (index === undefined || plan?.dom !== 'incoming') {
        continue;
      }
      const el = cloneElement(name.element);
      setAttr(el, 'localSheetId', String(index));
      setText(el, this.formula(name.formula, 'incoming', plan, { name: name.name }));
      names.push(el);
    }
    const definedNames = childNamed(dom, 'definedNames');
    if (definedNames !== undefined) {
      definedNames.children = names;
      if (names.length === 0) {
        removeChild(dom, definedNames);
      }
    } else if (names.length > 0) {
      const index = dom.children.indexOf(sheets);
      dom.children.splice(index + 1, 0, element(`${prefix}definedNames`, [], names));
    }

    // Active and first visible tab must point at an existing sheet.
    for (const view of childrenNamed(childNamed(dom, 'bookViews') ?? element('x'), 'workbookView')) {
      for (const attr of ['activeTab', 'firstSheet']) {
        const value = getAttr(view, attr);
        if (value !== undefined) {
          const index = outputIndexOfCurrent.get(Number(value));
          setAttr(view, attr, String(index ?? 0));
        }
      }
    }

    // Recalculate everything on load; the calculation chain no longer matches the cells.
    let calcPr = childNamed(dom, 'calcPr');
    if (calcPr === undefined) {
      calcPr = element(`${prefix}calcPr`);
      const index = dom.children.findIndex((c) => c.kind === 'element' && CALC_PR_FOLLOWERS.includes(localName(c.name)));
      dom.children.splice(index < 0 ? dom.children.length : index, 0, calcPr);
    }
    setAttr(calcPr, 'fullCalcOnLoad', '1');
    const workbookPart = current.workbookPart;
    for (const rel of this.pkg.related(workbookPart, REL.calcChain)) {
      this.pkg.remove(rel.target);
    }
    this.pkg.setRels(
      workbookPart,
      this.pkg.rels(workbookPart).filter((r) => r.type !== REL.calcChain),
    );
    this.pkg.write(workbookPart, serializeDocument(dom));
  }

  private writeStylesAndStrings(): void {
    const current = this.sources.current;
    const workbookPart = current.workbookPart;
    if (this.styles.changed) {
      const part = current.stylesPart ?? 'xl/styles.xml';
      this.pkg.write(part, this.styles.target.serialize(), 'application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml');
      if (current.stylesPart === undefined) {
        this.pkg.addRel(workbookPart, REL.styles, part);
      }
    }
    if (this.strings.changed || (this.hadStrings && this.rewritten.length + this.added.length > 0)) {
      const part = current.sharedStringsPart ?? 'xl/sharedStrings.xml';
      this.pkg.write(part, this.strings.serialize(this.stringRefs), CONTENT_TYPE.sharedStrings);
      if (current.sharedStringsPart === undefined) {
        this.pkg.addRel(workbookPart, REL.sharedStrings, part);
      }
    }
  }
}

interface OutputEntry {
  readonly element: XmlElement;
  readonly plan: SheetPlan | undefined;
  readonly currentIndex: number | undefined;
  readonly incomingIndex?: number;
}

function attrText(attrs: readonly (readonly [string, string])[]): string {
  return attrs.map(([n, v]) => ` ${n}="${escapeAttr(v)}"`).join('');
}

/** ows:cols extent of an A1 range, or undefined when it does not parse. */
function areaSize(ref: string): string | undefined {
  const range = parseRange(ref);
  return range === undefined ? undefined : `${range.to.row - range.from.row}:${range.to.col - range.from.col}`;
}

/** Display name of a table part, as formulas refer to it. */
function tableName(table: XmlElement): string {
  return getAttr(table, 'displayName') ?? getAttr(table, 'name') ?? '';
}

function findSheetData(dom: XmlElement): XmlElement | undefined {
  return dom.children.find((c): c is XmlElement => c.kind === 'element' && localName(c.name) === 'sheetData');
}


/**
 * Writes the merged workbook for `session`. In `final` mode it throws when a conflict is unresolved
 * and returns the blockers instead of bytes when the result cannot be written safely.
 */
export function writeMergedWorkbook(sources: MergeSources, session: MergeSession, mode: WriteMode = 'final'): WriteResult {
  if (mode === 'final' && unresolvedCount(session) > 0) {
    throw new ExcelMergeError(ErrorCodes.mergeBlocked, `The merge still has ${unresolvedCount(session)} unresolved conflict(s). Nothing was written.`, {
      filesChanged: false,
      nextStep: 'Resolve every conflict, then choose Accept Merge again.',
    });
  }
  const result = buildResult(session, mode === 'final' ? 'placeholder' : 'current');
  if (result.kind !== 'merge') {
    throw new ExcelMergeError(ErrorCodes.mergeBlocked, 'This resolution keeps or deletes the whole file; there is no workbook to merge.', {
      filesChanged: false,
      nextStep: 'Keep the chosen version of the file instead.',
    });
  }
  return new Writer(sources, session.diff, result, mode).run();
}