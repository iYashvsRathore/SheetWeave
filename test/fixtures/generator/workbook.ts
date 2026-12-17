import { PackageBuilder } from './package';
import { buildVbaProject, type VbaModuleSpec } from './vba';
import { absoluteRange, attrs, cellRef, columnLetters, escapeXml, NS, XML_DECLARATION } from './xml';

/**
 * Minimal, deterministic SpreadsheetML writer for test fixtures. It is deliberately independent
 * of src/ooxml so fixtures are not produced by the code under test.
 */

export type Scalar = string | number | boolean | null;

export interface CellSpec {
  /** Literal value, or the cached result of a formula. */
  readonly v?: Scalar;
  /** Formula text without the leading '='. For shared formulas only the master carries it. */
  readonly f?: string;
  /** Shared formula membership; the master cell also gives the shared range `ref`. */
  readonly shared?: { readonly si: number; readonly ref?: string };
  /** Index into cellXfs; see {@link Styles}. */
  readonly s?: number;
}

export type CellInput = Scalar | CellSpec;
export type RowInput = readonly CellInput[];

export interface TableSpec {
  readonly name: string;
  /** A1 range including the header row. Column names are read from the header cells. */
  readonly ref: string;
}

export interface ChartSpec {
  readonly title: string;
  /** Anchor in 0-based cells. */
  readonly from: { readonly row: number; readonly col: number };
  readonly to: { readonly row: number; readonly col: number };
  /** 0-based inclusive row range of the categories and values on this sheet. */
  readonly firstRow: number;
  readonly lastRow: number;
  readonly categoryCol: number;
  readonly valueCol: number;
  /** Row of the series name cell (above the values). */
  readonly seriesNameRow: number;
}

export interface PivotSpec {
  readonly name: string;
  /** Source sheet name and 0-based inclusive range with headers in the first row. */
  readonly sourceSheet: string;
  readonly sourceLastRow: number;
  readonly sourceLastCol: number;
  readonly rowField: number;
  readonly dataField: number;
  /** Top-left cell of the rendered pivot table on this sheet (0-based). */
  readonly at: { readonly row: number; readonly col: number };
}

export interface SheetSpec {
  readonly name: string;
  readonly sheetId: number;
  readonly rows: readonly RowInput[];
  readonly codeName?: string;
  readonly columnWidths?: readonly number[];
  readonly freezeHeader?: boolean;
  /** Apply the bold header style to row 1 cells without an explicit style. Default true. */
  readonly styleHeader?: boolean;
  readonly autoFilter?: string;
  readonly mergeCells?: readonly string[];
  readonly conditionalFormatting?: readonly { readonly sqref: string; readonly greaterThan: number }[];
  readonly listValidations?: readonly { readonly sqref: string; readonly values: readonly string[] }[];
  readonly table?: TableSpec;
  readonly chart?: ChartSpec;
  readonly pivot?: PivotSpec;
  /** Legacy notes (comments) with their VML shapes. */
  readonly notes?: readonly { readonly ref: string; readonly author: string; readonly text: string }[];
  /** External hyperlinks. The URLs are only stored; nothing is fetched. */
  readonly hyperlinks?: readonly { readonly ref: string; readonly target: string }[];
}

export interface DefinedNameSpec {
  readonly name: string;
  readonly ref: string;
  readonly localSheetId?: number;
  readonly hidden?: boolean;
}

export interface WorkbookSpec {
  readonly sheets: readonly SheetSpec[];
  readonly definedNames?: readonly DefinedNameSpec[];
  /** Standard modules. Supplying this makes the workbook macro-enabled (.xlsm). */
  readonly vbaModules?: readonly VbaModuleSpec[];
  /** Write xl/calcChain.xml listing every formula cell, as Excel does. */
  readonly calcChain?: boolean;
  readonly activeSheet?: number;
  /** Add the {@link Styles.highlight} cell format (bold red font, yellow fill, `0.0%`) to the style sheet. */
  readonly extendedStyles?: boolean;
}

/** cellXfs indices written by {@link stylesXml}. */
export const Styles = {
  default: 0,
  header: 1,
  integer: 2,
  decimal: 3,
  title: 4,
  date: 5,
  /** Only present with `extendedStyles`. */
  highlight: 6,
} as const;

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const SML = 'application/vnd.openxmlformats-officedocument.spreadsheetml';
const CT = {
  workbook: `${SML}.sheet.main+xml`,
  macroWorkbook: 'application/vnd.ms-excel.sheet.macroEnabled.main+xml',
  worksheet: `${SML}.worksheet+xml`,
  sharedStrings: `${SML}.sharedStrings+xml`,
  styles: `${SML}.styles+xml`,
  calcChain: `${SML}.calcChain+xml`,
  table: `${SML}.table+xml`,
  pivotTable: `${SML}.pivotTable+xml`,
  pivotCacheDefinition: `${SML}.pivotCacheDefinition+xml`,
  pivotCacheRecords: `${SML}.pivotCacheRecords+xml`,
  drawing: 'application/vnd.openxmlformats-officedocument.drawing+xml',
  chart: 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml',
  vbaProject: 'application/vnd.ms-office.vbaProject',
  comments: `${SML}.comments+xml`,
  vml: 'application/vnd.openxmlformats-officedocument.vmlDrawing',
  core: 'application/vnd.openxmlformats-package.core-properties+xml',
  app: 'application/vnd.openxmlformats-officedocument.extended-properties+xml',
} as const;

export function isMacroEnabled(spec: WorkbookSpec): boolean {
  return spec.vbaModules !== undefined;
}

export interface WorkbookDescription {
  readonly macroEnabled: boolean;
  /** `lastRow` is the 1-based last row that holds a cell, as Excel's used range reports it. */
  readonly sheets: readonly { readonly name: string; readonly sheetId: number; readonly lastRow: number }[];
  readonly charts: number;
  readonly pivotTables: number;
  readonly tables: number;
}

/** Facts about a workbook spec that independent readers (tests, Excel) can check. */
export function describeWorkbook(spec: WorkbookSpec): WorkbookDescription {
  const byName = new Map(spec.sheets.map((s) => [s.name, s]));
  return {
    macroEnabled: isMacroEnabled(spec),
    sheets: spec.sheets.map((sheet) => {
      let lastRow = 0;
      sheet.rows.forEach((row, r) => {
        if (row.some((cell) => normaliseCell(cell) !== undefined)) {
          lastRow = r + 1;
        }
      });
      if (sheet.pivot !== undefined) {
        const source = byName.get(sheet.pivot.sourceSheet);
        const labels = source === undefined ? 0 : pivotSummary(source.rows, sheet.pivot).labels.length;
        lastRow = Math.max(lastRow, sheet.pivot.at.row + labels + 2);
      }
      return { name: sheet.name, sheetId: sheet.sheetId, lastRow };
    }),
    charts: spec.sheets.filter((s) => s.chart !== undefined).length,
    pivotTables: spec.sheets.filter((s) => s.pivot !== undefined).length,
    tables: spec.sheets.filter((s) => s.table !== undefined).length,
  };
}

export function normaliseCell(cell: CellInput | undefined): CellSpec | undefined {
  if (cell === undefined || cell === null) {
    return undefined;
  }
  return typeof cell === 'object' ? cell : { v: cell };
}

class SharedStrings {
  private readonly index = new Map<string, number>();
  private count = 0;
  add(value: string): number {
    this.count++;
    let i = this.index.get(value);
    if (i === undefined) {
      i = this.index.size;
      this.index.set(value, i);
    }
    return i;
  }
  toXml(): string {
    let xml = `${XML_DECLARATION}<sst xmlns="${NS.main}"${attrs({ count: this.count, uniqueCount: this.index.size })}>`;
    for (const value of this.index.keys()) {
      xml += `<si>${textElement(value)}</si>`;
    }
    return `${xml}</sst>`;
  }
}

function textElement(value: string): string {
  const preserve = /^\s|\s$|\n/.test(value) ? ' xml:space="preserve"' : '';
  return `<t${preserve}>${escapeXml(value)}</t>`;
}

/** Computes the rendered output of a single-row-field, single-data-field pivot table. */
export function pivotSummary(source: readonly RowInput[], spec: PivotSpec): { labels: string[]; sums: number[]; cacheItems: string[] } {
  const cacheItems: string[] = [];
  const sums = new Map<string, number>();
  for (let r = 1; r <= spec.sourceLastRow; r++) {
    const label = String(normaliseCell(source[r]?.[spec.rowField])?.v ?? '');
    const value = Number(normaliseCell(source[r]?.[spec.dataField])?.v ?? 0);
    if (!sums.has(label)) {
      cacheItems.push(label);
      sums.set(label, 0);
    }
    sums.set(label, (sums.get(label) as number) + value);
  }
  const labels = [...cacheItems].sort();
  return { labels, sums: labels.map((l) => sums.get(l) as number), cacheItems };
}

export function buildWorkbook(spec: WorkbookSpec): Uint8Array {
  validateSpec(spec);
  const pkg = new PackageBuilder();
  const sst = new SharedStrings();
  const macro = isMacroEnabled(spec);
  const sheetsByName = new Map(spec.sheets.map((s) => [s.name, s]));

  pkg.addPart('docProps/core.xml', coreXml(), CT.core);
  pkg.addPart('docProps/app.xml', appXml(), CT.app);
  pkg.relate('', `${REL}/officeDocument`, 'xl/workbook.xml');
  pkg.relate('', 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties', 'docProps/core.xml');
  pkg.relate('', `${REL}/extended-properties`, 'docProps/app.xml');

  const wbPart = 'xl/workbook.xml';
  const sheetRelIds: string[] = [];
  const pivotCaches: { cacheId: number; relId: string }[] = [];
  const formulaCells: { ref: string; sheetId: number }[] = [];
  let tableCount = 0;
  let drawingCount = 0;
  let pivotCount = 0;
  let noteCount = 0;

  spec.sheets.forEach((sheet, index) => {
    const partName = `xl/worksheets/sheet${index + 1}.xml`;
    sheetRelIds.push(pkg.relate(wbPart, `${REL}/worksheet`, `worksheets/sheet${index + 1}.xml`));
    const rows = sheet.rows.map((row) => [...row]);
    const tail: string[] = [];

    if (sheet.pivot !== undefined) {
      pivotCount++;
      const pivot = sheet.pivot;
      const source = sheetsByName.get(pivot.sourceSheet);
      if (source === undefined) {
        throw new Error(`Pivot source sheet ${pivot.sourceSheet} not found`);
      }
      const summary = pivotSummary(source.rows, pivot);
      placePivotCells(rows, pivot, source.rows, summary);
      const defPart = `xl/pivotCache/pivotCacheDefinition${pivotCount}.xml`;
      const recPart = `xl/pivotCache/pivotCacheRecords${pivotCount}.xml`;
      const tablePart = `xl/pivotTables/pivotTable${pivotCount}.xml`;
      const recRel = pkg.relate(defPart, `${REL}/pivotCacheRecords`, `pivotCacheRecords${pivotCount}.xml`);
      pkg.addPart(defPart, pivotCacheDefinitionXml(source, pivot, summary.cacheItems, recRel), CT.pivotCacheDefinition);
      pkg.addPart(recPart, pivotCacheRecordsXml(source, pivot, summary.cacheItems), CT.pivotCacheRecords);
      pkg.addPart(tablePart, pivotTableXml(source, pivot, summary.labels, pivotCount), CT.pivotTable);
      pkg.relate(tablePart, `${REL}/pivotCacheDefinition`, `../pivotCache/pivotCacheDefinition${pivotCount}.xml`);
      pkg.relate(partName, `${REL}/pivotTable`, `../pivotTables/pivotTable${pivotCount}.xml`);
      pivotCaches.push({ cacheId: pivotCount, relId: pkg.relate(wbPart, `${REL}/pivotCacheDefinition`, `pivotCache/pivotCacheDefinition${pivotCount}.xml`) });
    }

    if (sheet.chart !== undefined) {
      drawingCount++;
      const drawingPart = `xl/drawings/drawing${drawingCount}.xml`;
      const chartPart = `xl/charts/chart${drawingCount}.xml`;
      const chartRel = pkg.relate(drawingPart, `${REL}/chart`, `../charts/chart${drawingCount}.xml`);
      pkg.addPart(drawingPart, drawingXml(sheet.chart, chartRel), CT.drawing);
      pkg.addPart(chartPart, chartXml(sheet, sheet.chart), CT.chart);
      const drawingRel = pkg.relate(partName, `${REL}/drawing`, `../drawings/drawing${drawingCount}.xml`);
      tail.push(`<drawing r:id="${drawingRel}"/>`);
    }

    if (sheet.notes !== undefined && sheet.notes.length > 0) {
      noteCount++;
      pkg.addPart(`xl/comments${noteCount}.xml`, commentsXml(sheet.notes), CT.comments);
      pkg.addPart(`xl/drawings/vmlDrawing${noteCount}.vml`, vmlXml(sheet.notes, noteCount));
      pkg.addDefault('vml', CT.vml);
      pkg.relate(partName, `${REL}/comments`, `../comments${noteCount}.xml`);
      const vmlRel = pkg.relate(partName, `${REL}/vmlDrawing`, `../drawings/vmlDrawing${noteCount}.vml`);
      tail.push(`<legacyDrawing r:id="${vmlRel}"/>`);
    }

    let hyperlinks = '';
    if (sheet.hyperlinks !== undefined && sheet.hyperlinks.length > 0) {
      hyperlinks = '<hyperlinks>';
      for (const link of sheet.hyperlinks) {
        hyperlinks += `<hyperlink${attrs({ ref: link.ref, 'r:id': pkg.relate(partName, `${REL}/hyperlink`, link.target, true) })}/>`;
      }
      hyperlinks += '</hyperlinks>';
    }

    if (sheet.table !== undefined) {
      tableCount++;
      const tablePart = `xl/tables/table${tableCount}.xml`;
      pkg.addPart(tablePart, tableXml(sheet, sheet.table, tableCount), CT.table);
      const tableRel = pkg.relate(partName, `${REL}/table`, `../tables/table${tableCount}.xml`);
      tail.push(`<tableParts count="1"><tablePart r:id="${tableRel}"/></tableParts>`);
    }

    pkg.addPart(partName, worksheetXml(sheet, rows, sst, index === (spec.activeSheet ?? 0), tail, hyperlinks, (ref) => formulaCells.push({ ref, sheetId: sheet.sheetId })), CT.worksheet);
  });

  pkg.relate(wbPart, `${REL}/styles`, 'styles.xml');
  pkg.addPart('xl/styles.xml', stylesXml(spec.extendedStyles === true), CT.styles);
  pkg.relate(wbPart, `${REL}/sharedStrings`, 'sharedStrings.xml');
  pkg.addPart('xl/sharedStrings.xml', sst.toXml(), CT.sharedStrings);

  if (spec.calcChain === true && formulaCells.length > 0) {
    pkg.relate(wbPart, `${REL}/calcChain`, 'calcChain.xml');
    pkg.addPart('xl/calcChain.xml', calcChainXml(formulaCells), CT.calcChain);
  }

  if (macro) {
    const modules: VbaModuleSpec[] = [
      { name: 'ThisWorkbook', type: 'document' },
      ...spec.sheets.map((s): VbaModuleSpec => ({ name: s.codeName as string, type: 'document' })),
      ...(spec.vbaModules ?? []),
    ];
    pkg.relate(wbPart, 'http://schemas.microsoft.com/office/2006/relationships/vbaProject', 'vbaProject.bin');
    pkg.addPart('xl/vbaProject.bin', buildVbaProject({ modules }), CT.vbaProject);
  }

  pkg.addPart(wbPart, workbookXml(spec, sheetRelIds, pivotCaches, macro), macro ? CT.macroWorkbook : CT.workbook);
  return pkg.toZip();
}

function validateSpec(spec: WorkbookSpec): void {
  if (spec.sheets.length === 0) {
    throw new Error('A workbook needs at least one sheet');
  }
  const names = new Set<string>();
  const ids = new Set<number>();
  for (const sheet of spec.sheets) {
    const key = sheet.name.toUpperCase();
    if (names.has(key) || ids.has(sheet.sheetId)) {
      throw new Error(`Duplicate sheet name or id: ${sheet.name} (${sheet.sheetId})`);
    }
    if (sheet.name.length > 31 || /[\\/?*[\]:]/.test(sheet.name)) {
      throw new Error(`Invalid sheet name ${sheet.name}`);
    }
    if (isMacroEnabled(spec) && sheet.codeName === undefined) {
      throw new Error(`Macro-enabled fixtures need a codeName for sheet ${sheet.name}`);
    }
    if (spec.extendedStyles !== true && sheet.rows.some((row) => row.some((cell) => normaliseCell(cell)?.s === Styles.highlight))) {
      throw new Error(`Sheet ${sheet.name} uses the highlight style without extendedStyles`);
    }
    names.add(key);
    ids.add(sheet.sheetId);
  }
}

function placePivotCells(
  rows: CellInput[][],
  pivot: PivotSpec,
  source: readonly RowInput[],
  summary: { labels: string[]; sums: number[] },
): void {
  const set = (r: number, c: number, value: CellInput): void => {
    while (rows.length <= r) {
      rows.push([]);
    }
    const row = rows[r] as CellInput[];
    while (row.length <= c) {
      row.push(null);
    }
    row[c] = value;
  };
  const dataName = String(normaliseCell(source[0]?.[pivot.dataField])?.v ?? '');
  set(pivot.at.row, pivot.at.col, { v: 'Row Labels', s: Styles.header });
  set(pivot.at.row, pivot.at.col + 1, { v: `Sum of ${dataName}`, s: Styles.header });
  summary.labels.forEach((label, i) => {
    set(pivot.at.row + 1 + i, pivot.at.col, label);
    set(pivot.at.row + 1 + i, pivot.at.col + 1, summary.sums[i] as number);
  });
  const total = summary.sums.reduce((a, b) => a + b, 0);
  set(pivot.at.row + 1 + summary.labels.length, pivot.at.col, { v: 'Grand Total', s: Styles.header });
  set(pivot.at.row + 1 + summary.labels.length, pivot.at.col + 1, { v: total, s: Styles.header });
}

function worksheetXml(
  sheet: SheetSpec,
  rows: readonly RowInput[],
  sst: SharedStrings,
  active: boolean,
  tail: readonly string[],
  hyperlinks: string,
  onFormula: (ref: string) => void,
): string {
  let maxCol = 0;
  let maxRow = 0;
  let data = '';
  rows.forEach((row, r) => {
    let cells = '';
    row.forEach((input, c) => {
      const cell = normaliseCell(input);
      if (cell === undefined) {
        return;
      }
      maxCol = Math.max(maxCol, c);
      maxRow = Math.max(maxRow, r);
      const ref = cellRef(r, c);
      const style = cell.s ?? (r === 0 && sheet.styleHeader !== false && typeof cell.v === 'string' ? Styles.header : undefined);
      cells += cellXml(ref, cell, style, sst);
      if (cell.f !== undefined || cell.shared !== undefined) {
        onFormula(ref);
      }
    });
    if (cells !== '') {
      data += `<row r="${r + 1}">${cells}</row>`;
    }
  });

  let xml = `${XML_DECLARATION}<worksheet xmlns="${NS.main}" xmlns:r="${NS.rel}">`;
  if (sheet.codeName !== undefined) {
    xml += `<sheetPr${attrs({ codeName: sheet.codeName })}/>`;
  }
  xml += `<dimension ref="A1:${columnLetters(maxCol)}${maxRow + 1}"/>`;
  xml += `<sheetViews><sheetView${attrs({ tabSelected: active ? 1 : undefined, workbookViewId: 0 })}>`;
  if (sheet.freezeHeader === true) {
    xml += '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A2" sqref="A2"/>';
  }
  xml += '</sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/>';
  if (sheet.columnWidths !== undefined && sheet.columnWidths.length > 0) {
    xml += '<cols>';
    sheet.columnWidths.forEach((width, i) => {
      xml += `<col${attrs({ min: i + 1, max: i + 1, width, customWidth: 1 })}/>`;
    });
    xml += '</cols>';
  }
  xml += `<sheetData>${data}</sheetData>`;
  if (sheet.autoFilter !== undefined) {
    xml += `<autoFilter ref="${sheet.autoFilter}"/>`;
  }
  if (sheet.mergeCells !== undefined && sheet.mergeCells.length > 0) {
    xml += `<mergeCells count="${sheet.mergeCells.length}">${sheet.mergeCells.map((m) => `<mergeCell ref="${m}"/>`).join('')}</mergeCells>`;
  }
  (sheet.conditionalFormatting ?? []).forEach((cf, i) => {
    xml += `<conditionalFormatting sqref="${cf.sqref}"><cfRule type="cellIs" dxfId="0" priority="${i + 1}" operator="greaterThan"><formula>${cf.greaterThan}</formula></cfRule></conditionalFormatting>`;
  });
  const validations = sheet.listValidations ?? [];
  if (validations.length > 0) {
    xml += `<dataValidations count="${validations.length}">`;
    for (const dv of validations) {
      xml += `<dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="${dv.sqref}"><formula1>${escapeXml(`"${dv.values.join(',')}"`)}</formula1></dataValidation>`;
    }
    xml += '</dataValidations>';
  }
  xml += hyperlinks;
  xml += '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>';
  return `${xml}${tail.join('')}</worksheet>`;
}

function cellXml(ref: string, cell: CellSpec, style: number | undefined, sst: SharedStrings): string {
  const s = style === undefined || style === 0 ? undefined : style;
  const isFormula = cell.f !== undefined || cell.shared !== undefined;
  if (isFormula) {
    let f: string;
    if (cell.shared !== undefined) {
      f = cell.f !== undefined
        ? `<f${attrs({ t: 'shared', ref: cell.shared.ref, si: cell.shared.si })}>${escapeXml(cell.f)}</f>`
        : `<f${attrs({ t: 'shared', si: cell.shared.si })}/>`;
    } else {
      f = `<f>${escapeXml(cell.f as string)}</f>`;
    }
    const v = cell.v;
    if (typeof v === 'string') {
      return `<c${attrs({ r: ref, s, t: 'str' })}>${f}<v>${escapeXml(v)}</v></c>`;
    }
    if (typeof v === 'boolean') {
      return `<c${attrs({ r: ref, s, t: 'b' })}>${f}<v>${v ? 1 : 0}</v></c>`;
    }
    return `<c${attrs({ r: ref, s })}>${f}${typeof v === 'number' ? `<v>${v}</v>` : ''}</c>`;
  }
  const v = cell.v;
  if (typeof v === 'string') {
    return `<c${attrs({ r: ref, s, t: 's' })}><v>${sst.add(v)}</v></c>`;
  }
  if (typeof v === 'boolean') {
    return `<c${attrs({ r: ref, s, t: 'b' })}><v>${v ? 1 : 0}</v></c>`;
  }
  if (typeof v === 'number') {
    if (!Number.isFinite(v)) {
      throw new Error(`Non-finite number in ${ref}`);
    }
    return `<c${attrs({ r: ref, s })}><v>${v}</v></c>`;
  }
  // Style-only cell.
  return `<c${attrs({ r: ref, s })}/>`;
}

function workbookXml(
  spec: WorkbookSpec,
  sheetRelIds: readonly string[],
  pivotCaches: readonly { cacheId: number; relId: string }[],
  macro: boolean,
): string {
  let xml = `${XML_DECLARATION}<workbook xmlns="${NS.main}" xmlns:r="${NS.rel}">`;
  xml += `<workbookPr${attrs({ codeName: macro ? 'ThisWorkbook' : undefined, defaultThemeVersion: 166925 })}/>`;
  xml += `<bookViews><workbookView${attrs({ xWindow: 0, yWindow: 0, windowWidth: 28800, windowHeight: 12300, activeTab: spec.activeSheet ?? 0 })}/></bookViews>`;
  xml += '<sheets>';
  spec.sheets.forEach((sheet, i) => {
    xml += `<sheet${attrs({ name: sheet.name, sheetId: sheet.sheetId, 'r:id': sheetRelIds[i] })}/>`;
  });
  xml += '</sheets>';
  const names = spec.definedNames ?? [];
  if (names.length > 0) {
    xml += '<definedNames>';
    for (const dn of names) {
      xml += `<definedName${attrs({ name: dn.name, localSheetId: dn.localSheetId, hidden: dn.hidden })}>${escapeXml(dn.ref)}</definedName>`;
    }
    xml += '</definedNames>';
  }
  xml += '<calcPr calcId="191029"/>';
  if (pivotCaches.length > 0) {
    xml += `<pivotCaches>${pivotCaches.map((p) => `<pivotCache cacheId="${p.cacheId}" r:id="${p.relId}"/>`).join('')}</pivotCaches>`;
  }
  return `${xml}</workbook>`;
}

export function stylesXml(extended = false): string {
  // The extended sheet adds one custom number format, font, fill and cell format (Styles.highlight),
  // so a workbook that uses it has a style the standard sheet lacks.
  return (
    `${XML_DECLARATION}<styleSheet xmlns="${NS.main}">` +
    (extended ? '<numFmts count="1"><numFmt numFmtId="164" formatCode="0.0%"/></numFmts>' : '') +
    `<fonts count="${extended ? 4 : 3}">` +
    '<font><sz val="11"/><color theme="1"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font>' +
    '<font><b/><sz val="11"/><color theme="1"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font>' +
    '<font><b/><sz val="14"/><color theme="1"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font>' +
    (extended ? '<font><b/><sz val="11"/><color rgb="FFC00000"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font>' : '') +
    '</fonts>' +
    `<fills count="${extended ? 4 : 3}"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>` +
    '<fill><patternFill patternType="solid"><fgColor rgb="FFDDEBF7"/><bgColor indexed="64"/></patternFill></fill>' +
    (extended ? '<fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/><bgColor indexed="64"/></patternFill></fill>' : '') +
    '</fills>' +
    '<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border>' +
    '<border><left/><right/><top/><bottom style="thin"><color indexed="64"/></bottom><diagonal/></border></borders>' +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    `<cellXfs count="${extended ? 7 : 6}">` +
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
    '<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"/>' +
    '<xf numFmtId="3" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' +
    '<xf numFmtId="4" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' +
    '<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/>' +
    '<xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' +
    (extended ? '<xf numFmtId="164" fontId="3" fillId="3" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1"/>' : '') +
    '</cellXfs>' +
    '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
    '<dxfs count="1"><dxf><font><color rgb="FF9C0006"/></font><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf></dxfs>' +
    '<tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/>' +
    '</styleSheet>'
  );
}

function commentsXml(notes: NonNullable<SheetSpec['notes']>): string {
  const authors = [...new Set(notes.map((n) => n.author))];
  let xml = `${XML_DECLARATION}<comments xmlns="${NS.main}"><authors>${authors.map((a) => `<author>${escapeXml(a)}</author>`).join('')}</authors><commentList>`;
  for (const note of notes) {
    xml += `<comment${attrs({ ref: note.ref, authorId: authors.indexOf(note.author) })}><text><r><t xml:space="preserve">${escapeXml(note.text)}</t></r></text></comment>`;
  }
  return `${xml}</commentList></comments>`;
}

/** The VML shapes Excel needs to display notes. Shape ids use block `n` (1024 * n + k). */
function vmlXml(notes: NonNullable<SheetSpec['notes']>, block: number): string {
  let xml =
    '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">' +
    `<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="${block}"/></o:shapelayout>` +
    '<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>';
  notes.forEach((note, i) => {
    const m = /^([A-Z]+)(\d+)$/.exec(note.ref);
    if (m === null) {
      throw new Error(`Invalid note ref ${note.ref}`);
    }
    const row = Number(m[2]) - 1;
    const col = letterIndex(m[1] as string);
    xml +=
      `<v:shape id="_x0000_s${block * 1024 + i + 1}" type="#_x0000_t202" style="position:absolute;margin-left:80pt;margin-top:2pt;width:108pt;height:60pt;z-index:${i + 1};visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto">` +
      '<v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/>' +
      '<v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox>' +
      `<x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>${col + 1}, 15, ${row}, 2, ${col + 3}, 15, ${row + 4}, 4</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>${row}</x:Row><x:Column>${col}</x:Column></x:ClientData>` +
      '</v:shape>';
  });
  return `${xml}</xml>`;
}
function calcChainXml(cells: readonly { ref: string; sheetId: number }[]): string {
  let xml = `${XML_DECLARATION}<calcChain xmlns="${NS.main}">`;
  for (const cell of cells) {
    xml += `<c r="${cell.ref}" i="${cell.sheetId}"/>`;
  }
  return `${xml}</calcChain>`;
}

function tableXml(sheet: SheetSpec, table: TableSpec, id: number): string {
  const match = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(table.ref);
  if (match === null) {
    throw new Error(`Invalid table ref ${table.ref}`);
  }
  const headerRow = Number(match[2]) - 1;
  const first = letterIndex(match[1] as string);
  const last = letterIndex(match[3] as string);
  const columns: string[] = [];
  for (let c = first; c <= last; c++) {
    const header = normaliseCell(sheet.rows[headerRow]?.[c])?.v;
    if (typeof header !== 'string' || header === '') {
      throw new Error(`Table ${table.name} needs a text header in column ${columnLetters(c)}`);
    }
    columns.push(`<tableColumn${attrs({ id: c - first + 1, name: header })}/>`);
  }
  return (
    `${XML_DECLARATION}<table xmlns="${NS.main}"${attrs({ id, name: table.name, displayName: table.name, ref: table.ref, totalsRowShown: 0 })}>` +
    `<autoFilter ref="${table.ref}"/><tableColumns count="${columns.length}">${columns.join('')}</tableColumns>` +
    '<tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/></table>'
  );
}

function letterIndex(letters: string): number {
  let n = 0;
  for (const ch of letters) {
    n = n * 26 + (ch.charCodeAt(0) - 64);
  }
  return n - 1;
}

function drawingXml(chart: ChartSpec, chartRelId: string): string {
  const anchor = (tag: string, p: { row: number; col: number }): string =>
    `<xdr:${tag}><xdr:col>${p.col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${p.row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;
  return (
    `${XML_DECLARATION}<xdr:wsDr xmlns:xdr="${NS.drawing}" xmlns:a="${NS.a}">` +
    `<xdr:twoCellAnchor>${anchor('from', chart.from)}${anchor('to', chart.to)}` +
    '<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>' +
    '<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>' +
    `<a:graphic><a:graphicData uri="${NS.chart}"><c:chart xmlns:c="${NS.chart}" xmlns:r="${NS.rel}" r:id="${chartRelId}"/></a:graphicData></a:graphic>` +
    '</xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>'
  );
}

function chartXml(sheet: SheetSpec, chart: ChartSpec): string {
  const value = (r: number, c: number): Scalar | undefined => normaliseCell(sheet.rows[r]?.[c])?.v;
  const count = chart.lastRow - chart.firstRow + 1;
  let catPts = '';
  let valPts = '';
  for (let i = 0; i < count; i++) {
    catPts += `<c:pt idx="${i}"><c:v>${escapeXml(String(value(chart.firstRow + i, chart.categoryCol) ?? ''))}</c:v></c:pt>`;
    valPts += `<c:pt idx="${i}"><c:v>${Number(value(chart.firstRow + i, chart.valueCol) ?? 0)}</c:v></c:pt>`;
  }
  const seriesName = String(value(chart.seriesNameRow, chart.valueCol) ?? '');
  const nameRef = absoluteRange(sheet.name, chart.seriesNameRow, chart.valueCol, chart.seriesNameRow, chart.valueCol).replace(/:\$[A-Z]+\$\d+$/, '');
  const catRef = absoluteRange(sheet.name, chart.firstRow, chart.categoryCol, chart.lastRow, chart.categoryCol);
  const valRef = absoluteRange(sheet.name, chart.firstRow, chart.valueCol, chart.lastRow, chart.valueCol);
  return (
    `${XML_DECLARATION}<c:chartSpace xmlns:c="${NS.chart}" xmlns:a="${NS.a}" xmlns:r="${NS.rel}">` +
    '<c:roundedCorners val="0"/><c:chart>' +
    `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>${escapeXml(chart.title)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>` +
    '<c:autoTitleDeleted val="0"/><c:plotArea><c:layout/>' +
    '<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>' +
    '<c:ser><c:idx val="0"/><c:order val="0"/>' +
    `<c:tx><c:strRef><c:f>${escapeXml(nameRef)}</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>${escapeXml(seriesName)}</c:v></c:pt></c:strCache></c:strRef></c:tx>` +
    '<c:invertIfNegative val="0"/>' +
    `<c:cat><c:strRef><c:f>${escapeXml(catRef)}</c:f><c:strCache><c:ptCount val="${count}"/>${catPts}</c:strCache></c:strRef></c:cat>` +
    `<c:val><c:numRef><c:f>${escapeXml(valRef)}</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="${count}"/>${valPts}</c:numCache></c:numRef></c:val>` +
    '</c:ser><c:gapWidth val="150"/><c:axId val="500000001"/><c:axId val="500000002"/></c:barChart>' +
    '<c:catAx><c:axId val="500000001"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/>' +
    '<c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>' +
    '<c:crossAx val="500000002"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>' +
    '<c:valAx><c:axId val="500000002"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:majorGridlines/>' +
    '<c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>' +
    '<c:crossAx val="500000001"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>' +
    '</c:plotArea><c:legend><c:legendPos val="r"/><c:overlay val="0"/></c:legend><c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/>' +
    '</c:chart></c:chartSpace>'
  );
}

interface CacheField {
  readonly name: string;
  readonly numeric: boolean;
  readonly integer: boolean;
  readonly min: number;
  readonly max: number;
}

function cacheFields(source: SheetSpec, pivot: PivotSpec): CacheField[] {
  const fields: CacheField[] = [];
  for (let c = 0; c <= pivot.sourceLastCol; c++) {
    const values: Scalar[] = [];
    for (let r = 1; r <= pivot.sourceLastRow; r++) {
      values.push(normaliseCell(source.rows[r]?.[c])?.v ?? null);
    }
    const numeric = values.every((v) => typeof v === 'number');
    const numbers = numeric ? values : [];
    fields.push({
      name: String(normaliseCell(source.rows[0]?.[c])?.v ?? `Column${c + 1}`),
      numeric,
      integer: numeric && numbers.every((n) => Number.isInteger(n)),
      min: numeric ? Math.min(...numbers) : 0,
      max: numeric ? Math.max(...numbers) : 0,
    });
  }
  return fields;
}

function pivotCacheDefinitionXml(source: SheetSpec, pivot: PivotSpec, cacheItems: readonly string[], recordsRelId: string): string {
  const fields = cacheFields(source, pivot);
  let xml =
    `${XML_DECLARATION}<pivotCacheDefinition xmlns="${NS.main}" xmlns:r="${NS.rel}"` +
    `${attrs({ 'r:id': recordsRelId, refreshOnLoad: 1, refreshedBy: 'Fixture generator', refreshedDate: 46023, createdVersion: 6, refreshedVersion: 6, minRefreshableVersion: 3, recordCount: pivot.sourceLastRow })}>` +
    `<cacheSource type="worksheet"><worksheetSource${attrs({ ref: `A1:${cellRef(pivot.sourceLastRow, pivot.sourceLastCol)}`, sheet: pivot.sourceSheet })}/></cacheSource>` +
    `<cacheFields count="${fields.length}">`;
  fields.forEach((field, c) => {
    xml += `<cacheField${attrs({ name: field.name, numFmtId: 0 })}>`;
    if (c === pivot.rowField) {
      xml += `<sharedItems count="${cacheItems.length}">${cacheItems.map((s) => `<s v="${escapeXml(s)}"/>`).join('')}</sharedItems>`;
    } else if (field.numeric) {
      xml += `<sharedItems${attrs({ containsSemiMixedTypes: 0, containsString: 0, containsNumber: 1, containsInteger: field.integer ? 1 : undefined, minValue: field.min, maxValue: field.max })}/>`;
    } else {
      xml += '<sharedItems/>';
    }
    xml += '</cacheField>';
  });
  return `${xml}</cacheFields></pivotCacheDefinition>`;
}

function pivotCacheRecordsXml(source: SheetSpec, pivot: PivotSpec, cacheItems: readonly string[]): string {
  const fields = cacheFields(source, pivot);
  let xml = `${XML_DECLARATION}<pivotCacheRecords xmlns="${NS.main}" xmlns:r="${NS.rel}" count="${pivot.sourceLastRow}">`;
  for (let r = 1; r <= pivot.sourceLastRow; r++) {
    xml += '<r>';
    fields.forEach((field, c) => {
      const v = normaliseCell(source.rows[r]?.[c])?.v ?? null;
      if (c === pivot.rowField) {
        xml += `<x v="${cacheItems.indexOf(String(v ?? ''))}"/>`;
      } else if (field.numeric) {
        xml += `<n v="${Number(v)}"/>`;
      } else {
        xml += `<s v="${escapeXml(String(v ?? ''))}"/>`;
      }
    });
    xml += '</r>';
  }
  return `${xml}</pivotCacheRecords>`;
}

function pivotTableXml(source: SheetSpec, pivot: PivotSpec, sortedLabels: readonly string[], cacheId: number): string {
  const fields = cacheFields(source, pivot);
  const { cacheItems } = pivotSummary(source.rows, pivot);
  const k = sortedLabels.length;
  const ref = `${cellRef(pivot.at.row, pivot.at.col)}:${cellRef(pivot.at.row + k + 1, pivot.at.col + 1)}`;
  let xml =
    `${XML_DECLARATION}<pivotTableDefinition xmlns="${NS.main}"` +
    `${attrs({ name: pivot.name, cacheId, applyNumberFormats: 0, applyBorderFormats: 0, applyFontFormats: 0, applyPatternFormats: 0, applyAlignmentFormats: 0, applyWidthHeightFormats: 1, dataCaption: 'Values', updatedVersion: 6, minRefreshableVersion: 3, useAutoFormatting: 1, itemPrintTitles: 1, createdVersion: 6, indent: 0, outline: 1, outlineData: 1, multipleFieldFilters: 0 })}>` +
    `<location${attrs({ ref, firstHeaderRow: 1, firstDataRow: 1, firstDataCol: 1 })}/>` +
    `<pivotFields count="${fields.length}">`;
  fields.forEach((_field, c) => {
    if (c === pivot.rowField) {
      const items = sortedLabels.map((label) => `<item x="${cacheItems.indexOf(label)}"/>`).join('');
      xml += `<pivotField axis="axisRow" showAll="0"><items count="${k + 1}">${items}<item t="default"/></items></pivotField>`;
    } else if (c === pivot.dataField) {
      xml += '<pivotField dataField="1" showAll="0"/>';
    } else {
      xml += '<pivotField showAll="0"/>';
    }
  });
  xml += `</pivotFields><rowFields count="1"><field x="${pivot.rowField}"/></rowFields><rowItems count="${k + 1}">`;
  for (let i = 0; i < k; i++) {
    xml += i === 0 ? '<i><x/></i>' : `<i><x v="${i}"/></i>`;
  }
  xml += '<i t="grand"><x/></i></rowItems><colItems count="1"><i/></colItems>';
  const dataName = fields[pivot.dataField]?.name ?? '';
  xml += `<dataFields count="1"><dataField${attrs({ name: `Sum of ${dataName}`, fld: pivot.dataField, baseField: 0, baseItem: 0 })}/></dataFields>`;
  xml += '<pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1"/>';
  return `${xml}</pivotTableDefinition>`;
}

function coreXml(): string {
  return (
    `${XML_DECLARATION}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" ` +
    'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" ' +
    'xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
    '<dc:creator>SheetWeave fixture generator</dc:creator>' +
    '<dcterms:created xsi:type="dcterms:W3CDTF">2026-01-01T00:00:00Z</dcterms:created>' +
    '<dcterms:modified xsi:type="dcterms:W3CDTF">2026-01-01T00:00:00Z</dcterms:modified>' +
    '</cp:coreProperties>'
  );
}

function appXml(): string {
  return `${XML_DECLARATION}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Microsoft Excel</Application></Properties>`;
}
