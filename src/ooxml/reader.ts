import { moveFormula, parseRange, type Cell, type CellValue, type Row, type SheetModel, type WorkbookModel } from '../engine';
import { ErrorCodes, ExcelMergeError } from '../shared/errors';
import { assertZipWorkbook } from './detect';
import { Package, REL, type Relationship } from './package';
import { SharedStrings } from './sharedStrings';
import { Styles } from './styles';
import { childNamed, childrenNamed, decodeXml, element, elements, getAttr, numberAttr, getAttrLocal, localName, malformed, scanXml, textOf, type XmlElement } from './xml';
import type { ZipLimits } from './zip';

/**
 * Reads a workbook into the engine model plus everything the writer needs to copy cells faithfully:
 * raw cell records, row attributes, the worksheet markup around the cell data, styles and strings.
 */

export interface FormulaRecord {
  /** Formula text as written (`''` for a shared-formula follower). */
  readonly text: string;
  /** Every attribute of the `<f>` element, in order. */
  readonly attrs: readonly [string, string][];
  readonly type: 'normal' | 'shared' | 'array' | 'dataTable';
  readonly ref: string | undefined;
}

/** A cell as stored, which is also the engine's view of it (`value`, `formula`, `style`). */
export interface SourceCell extends Cell {
  readonly row: number;
  readonly col: number;
  /** Style index into `cellXfs`. */
  readonly s: number;
  readonly t: string | undefined;
  readonly v: string | undefined;
  readonly f: FormulaRecord | undefined;
  readonly is: XmlElement | undefined;
  /** Other attributes of `<c>` (for example `cm`, `vm`, `ph`). */
  readonly attrs: readonly [string, string][];
  /** Other child elements of `<c>` (for example `extLst`). */
  readonly extra: readonly XmlElement[];
}

export interface Area {
  readonly top: number;
  readonly left: number;
  readonly bottom: number;
  readonly right: number;
}

export interface TableInfo {
  readonly part: string;
  readonly name: string;
  readonly ref: Area;
}

export interface SourceSheet {
  readonly name: string;
  readonly sheetId: number;
  readonly part: string;
  readonly relId: string;
  /** The worksheet markup with an empty `sheetData` placeholder. */
  readonly dom: XmlElement;
  readonly sheetData: XmlElement;
  /** All stored cells; index 0 is Excel row 1. */
  readonly cells: readonly (readonly (SourceCell | null)[])[];
  /** Attributes of each `<row>` element other than `r` and `spans`. */
  readonly rowAttrs: readonly (readonly [string, string][] | undefined)[];
  /** The engine's view: cells inside pivot table output are left out. */
  readonly model: SheetModel;
  readonly sharedStringRefs: number;
  readonly pivotAreas: readonly Area[];
  readonly arrayAreas: readonly Area[];
  readonly tables: readonly TableInfo[];
  readonly rels: readonly Relationship[];
}

export interface SheetEntry {
  readonly name: string;
  readonly sheetId: number;
  readonly relId: string;
  readonly part: string;
  readonly type: string;
}

export interface DefinedName {
  readonly element: XmlElement;
  readonly name: string;
  readonly localSheetId: number | undefined;
  readonly formula: string;
}

export interface SourceWorkbook {
  readonly bytes: Uint8Array;
  readonly pkg: Package;
  readonly workbookPart: string;
  readonly workbookDom: XmlElement;
  readonly workbookRels: readonly Relationship[];
  readonly entries: readonly SheetEntry[];
  readonly sheets: readonly SourceSheet[];
  readonly definedNames: readonly DefinedName[];
  readonly styles: Styles;
  readonly stylesPart: string | undefined;
  readonly sharedStrings: SharedStrings | undefined;
  readonly sharedStringsPart: string | undefined;
  readonly model: WorkbookModel;
}

export interface ReadOptions {
  readonly limits?: ZipLimits;
}

const WORKBOOK_TYPES = new Set([
  'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',
  'application/vnd.ms-excel.sheet.macroEnabled.main+xml',
  'application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml',
  'application/vnd.ms-excel.template.macroEnabled.main+xml',
]);

/** Model formula given to array-formula members, so their cached results are not compared. */
export const ARRAY_MEMBER_FORMULA = 'ARRAY_MEMBER';

function unsupported(message: string, nextStep: string): never {
  throw new ExcelMergeError(ErrorCodes.unsupportedWorkbook, message, { filesChanged: false, nextStep });
}

export function parseArea(ref: string | undefined): Area | undefined {
  const range = ref === undefined ? undefined : parseRange(ref);
  return range === undefined ? undefined : { top: range.from.row, left: range.from.col, bottom: range.to.row, right: range.to.col };
}

export function readWorkbook(bytes: Uint8Array, options: ReadOptions = {}): SourceWorkbook {
  assertZipWorkbook(bytes);
  const pkg = Package.open(bytes, options.limits);
  const rootRels = pkg.rels('');
  if (rootRels.some((r) => r.type === REL.strictOfficeDocument)) {
    unsupported('The workbook is saved in Strict Open XML format, which is not supported.', 'Save it as a standard Excel Workbook (.xlsx) in Excel, or resolve the conflict in Excel.');
  }
  const main = rootRels.find((r) => r.type === REL.officeDocument && !r.external);
  if (main === undefined || !pkg.has(main.target)) {
    malformed('_rels/.rels', 'no workbook part');
  }
  const workbookPart = main.target;
  const mainType = pkg.contentType(workbookPart) ?? '';
  if (mainType.startsWith('application/vnd.ms-excel.sheet.binary')) {
    throw new ExcelMergeError(ErrorCodes.binaryWorkbook, 'The file is an Excel binary workbook (.xlsb), which is not supported.', {
      filesChanged: false,
      nextStep: 'Save the workbook as .xlsx or .xlsm in Excel, or resolve the conflict in Excel.',
    });
  }
  if (!WORKBOOK_TYPES.has(mainType)) {
    unsupported('The file is not a regular Excel workbook.', 'Resolve the conflict in Excel.');
  }
  const workbookDom = pkg.xml(workbookPart);
  const workbookRels = pkg.rels(workbookPart);
  const relById = new Map(workbookRels.map((r) => [r.id, r]));

  const stylesRel = workbookRels.find((r) => r.type === REL.styles && !r.external);
  const styles = stylesRel !== undefined && pkg.has(stylesRel.target) ? Styles.parse(decodeXml(pkg.read(stylesRel.target), stylesRel.target), stylesRel.target) : Styles.minimal();
  const sstRel = workbookRels.find((r) => r.type === REL.sharedStrings && !r.external);
  const sharedStrings = sstRel !== undefined && pkg.has(sstRel.target) ? SharedStrings.parse(decodeXml(pkg.read(sstRel.target), sstRel.target), sstRel.target) : undefined;

  const sheetsElement = childNamed(workbookDom, 'sheets');
  if (sheetsElement === undefined) {
    malformed(workbookPart, 'no sheets');
  }
  const entries: SheetEntry[] = childrenNamed(sheetsElement, 'sheet').map((s) => {
    const relId = getAttrLocal(s, 'id') ?? '';
    const rel = relById.get(relId);
    if (rel === undefined || rel.external || !pkg.has(rel.target)) {
      malformed(workbookPart, 'a sheet has no part');
    }
    return { name: getAttr(s, 'name') ?? '', sheetId: numberAttr(s, 'sheetId'), relId, part: rel.target, type: rel.type };
  });
  const sheets = entries.filter((e) => e.type === REL.worksheet).map((e) => readSheet(pkg, e, styles, sharedStrings));

  const names = childNamed(workbookDom, 'definedNames');
  const definedNames: DefinedName[] = (names === undefined ? [] : childrenNamed(names, 'definedName')).map((d) => {
    const local = getAttr(d, 'localSheetId');
    return { element: d, name: getAttr(d, 'name') ?? '', localSheetId: local === undefined ? undefined : Number(local), formula: textOf(d) };
  });

  return {
    bytes,
    pkg,
    workbookPart,
    workbookDom,
    workbookRels,
    entries,
    sheets,
    definedNames,
    styles,
    stylesPart: stylesRel?.target,
    sharedStrings,
    sharedStringsPart: sstRel?.target,
    model: { sheets: sheets.map((s) => s.model) },
  };
}

interface DraftCell {
  row: number;
  col: number;
  s: number;
  t: string | undefined;
  v: string | undefined;
  f: FormulaRecord | undefined;
  is: XmlElement | undefined;
  attrs: [string, string][];
  extra: XmlElement[];
  value: CellValue;
  formula?: string;
  style?: string;
}

function columnOf(ref: string): { row: number; col: number } | undefined {
  let col = 0;
  let i = 0;
  for (; i < ref.length; i++) {
    const code = ref.charCodeAt(i);
    if (code >= 65 && code <= 90) {
      col = col * 26 + code - 64;
    } else if (code >= 97 && code <= 122) {
      col = col * 26 + code - 96;
    } else {
      break;
    }
  }
  const row = Number(ref.slice(i));
  return i === 0 || i > 3 || !Number.isInteger(row) || row < 1 || col > 16_384 ? undefined : { row: row - 1, col: col - 1 };
}

function inlineText(is: XmlElement): string {
  let text = '';
  for (const child of elements(is)) {
    const name = localName(child.name);
    if (name === 't') {
      text += textOf(child);
    } else if (name === 'r') {
      const t = childNamed(child, 't');
      text += t === undefined ? '' : textOf(t);
    }
  }
  return text;
}

function readSheet(pkg: Package, entry: SheetEntry, styles: Styles, sst: SharedStrings | undefined): SourceSheet {
  const part = entry.part;
  const xml = decodeXml(pkg.read(part), part);
  const cells: (SourceCell | null)[][] = [];
  const rowAttrs: ([string, string][] | undefined)[] = [];
  const shared = new Map<string, { text: string; row: number; col: number }>();
  const followers: DraftCell[] = [];
  const arrayAreas: Area[] = [];
  let sharedStringRefs = 0;

  const domStack: XmlElement[] = [];
  let root: XmlElement | undefined;
  let sheetData: XmlElement | undefined;
  // Inside sheetData: 0 = between rows, 1 = in a row, 2 = in a cell, 3+ = inside a cell child.
  let depth = -1;
  let rowIndex = -1;
  let colIndex = -1;
  let cell: DraftCell | undefined;
  let capture: 'v' | 'f' | undefined;
  let captured = '';
  let fAttrs: [string, string][] = [];
  const childStack: XmlElement[] = [];

  const finishCell = (draft: DraftCell): void => {
    const { t, v } = draft;
    let value: CellValue;
    switch (t) {
      case 's': {
        const text = sst?.text(Number(v));
        if (text === undefined || v === undefined || v.trim() === '') {
          malformed(part, 'a cell refers to a missing shared string');
        }
        sharedStringRefs++;
        value = { type: 'string', value: text };
        break;
      }
      case 'str':
      case 'd':
        value = { type: 'string', value: v ?? '' };
        break;
      case 'inlineStr':
        value = { type: 'string', value: draft.is === undefined ? '' : inlineText(draft.is) };
        break;
      case 'b':
        value = { type: 'boolean', value: v === '1' || v === 'true' };
        break;
      case 'e':
        value = { type: 'error', value: v ?? '' };
        break;
      default: {
        if (v === undefined || v === '') {
          value = { type: 'blank' };
        } else {
          const n = Number(v);
          if (!Number.isFinite(n)) {
            malformed(part, 'a cell holds an invalid number');
          }
          value = { type: 'number', value: n };
        }
      }
    }
    draft.value = value;
    draft.style = styles.fingerprint(draft.s);
    const f = draft.f;
    if (f !== undefined) {
      if (f.type === 'shared') {
        const si = f.attrs.find((a) => a[0] === 'si')?.[1] ?? '';
        if (f.text === '') {
          followers.push(draft);
        } else {
          shared.set(si, { text: f.text, row: draft.row, col: draft.col });
          draft.formula = f.text;
        }
      } else if (f.type === 'dataTable') {
        const attr = (name: string): string => f.attrs.find((a) => a[0] === name)?.[1] ?? '';
        draft.formula = `TABLE(${attr('r1')},${attr('r2')})`;
      } else {
        draft.formula = f.text;
      }
      if ((f.type === 'array' || f.type === 'dataTable') && f.ref !== undefined) {
        const area = parseArea(f.ref);
        if (area !== undefined) {
          arrayAreas.push(area);
        }
      }
    }
    const row = cells[draft.row] as (SourceCell | null)[];
    while (row.length < draft.col) {
      row.push(null);
    }
    row.push(draft);
  };

  scanXml(xml, part, {
    open(name, attrs) {
      if (depth < 0) {
        const el = element(name, attrs);
        const parent = domStack[domStack.length - 1];
        if (parent === undefined) {
          root = el;
        } else {
          parent.children.push(el);
        }
        domStack.push(el);
        if (parent === root && localName(name) === 'sheetData' && root !== undefined) {
          sheetData = el;
          depth = 0;
        }
        return;
      }
      const local = localName(name);
      if (depth === 0) {
        if (local !== 'row') {
          malformed(part, 'unexpected element in sheetData');
        }
        const r = attrs.find((a) => a[0] === 'r')?.[1];
        const next = r === undefined ? rowIndex + 1 : Number(r) - 1;
        if (!Number.isInteger(next) || next <= rowIndex || next >= 1_048_576) {
          malformed(part, 'rows are out of order');
        }
        while (cells.length < next) {
          cells.push([]);
        }
        cells.push([]);
        rowIndex = next;
        colIndex = -1;
        const kept = attrs.filter((a) => a[0] !== 'r' && a[0] !== 'spans');
        rowAttrs[rowIndex] = kept.length > 0 ? kept : undefined;
        depth = 1;
        return;
      }
      if (depth === 1) {
        if (local !== 'c') {
          // Row-level extensions are not part of cell data.
          malformed(part, 'unexpected element in a row');
        }
        let s = 0;
        let t: string | undefined;
        let ref: string | undefined;
        const other: [string, string][] = [];
        for (const attr of attrs) {
          if (attr[0] === 'r') {
            ref = attr[1];
          } else if (attr[0] === 's') {
            s = Number(attr[1]);
          } else if (attr[0] === 't') {
            t = attr[1];
          } else {
            other.push(attr);
          }
        }
        let col = colIndex + 1;
        if (ref !== undefined) {
          const pos = columnOf(ref);
          if (pos?.row !== rowIndex) {
            malformed(part, 'a cell reference does not match its row');
          }
          col = pos.col;
        }
        if (col <= colIndex || !Number.isInteger(s) || s < 0) {
          malformed(part, 'cells are out of order');
        }
        colIndex = col;
        cell = { row: rowIndex, col, s, t, v: undefined, f: undefined, is: undefined, attrs: other, extra: [], value: { type: 'blank' } };
        depth = 2;
        return;
      }
      if (depth === 2) {
        depth = 3;
        if (local === 'v') {
          capture = 'v';
          captured = '';
        } else if (local === 'f') {
          capture = 'f';
          captured = '';
          fAttrs = attrs;
        } else {
          const el = element(name, attrs);
          childStack.push(el);
          if (local === 'is') {
            (cell as DraftCell).is = el;
          } else {
            (cell as DraftCell).extra.push(el);
          }
        }
        return;
      }
      depth++;
      const el = element(name, attrs);
      const parent = childStack[childStack.length - 1];
      if (parent === undefined) {
        malformed(part, 'unexpected markup in a cell value');
      }
      parent.children.push(el);
      childStack.push(el);
    },
    close() {
      if (depth < 0) {
        domStack.pop();
        return;
      }
      if (depth === 0) {
        // End of sheetData.
        domStack.pop();
        depth = -1;
        return;
      }
      if (depth === 1) {
        depth = 0;
        return;
      }
      if (depth === 2) {
        finishCell(cell as DraftCell);
        cell = undefined;
        depth = 1;
        return;
      }
      if (depth === 3 && capture !== undefined) {
        const draft = cell as DraftCell;
        if (capture === 'v') {
          draft.v = captured;
        } else {
          const type = fAttrs.find((a) => a[0] === 't')?.[1];
          draft.f = {
            text: captured,
            attrs: fAttrs,
            type: type === 'shared' || type === 'array' || type === 'dataTable' ? type : 'normal',
            ref: fAttrs.find((a) => a[0] === 'ref')?.[1],
          };
        }
        capture = undefined;
        depth = 2;
        return;
      }
      childStack.pop();
      depth--;
    },
    text(text) {
      if (depth < 0) {
        const parent = domStack[domStack.length - 1];
        parent?.children.push({ kind: 'text', text });
        return;
      }
      if (capture !== undefined) {
        captured += text;
        return;
      }
      if (depth >= 3) {
        childStack[childStack.length - 1]?.children.push({ kind: 'text', text });
      }
    },
    raw(raw) {
      if (depth < 0) {
        domStack[domStack.length - 1]?.children.push({ kind: 'raw', raw });
      }
    },
  });

  if (root === undefined || localName(root.name) !== 'worksheet') {
    malformed(part, 'not a worksheet');
  }
  if (sheetData === undefined) {
    sheetData = element(`${root.name.includes(':') ? root.name.slice(0, root.name.indexOf(':') + 1) : ''}sheetData`);
    const index = root.children.findIndex((c) => c.kind === 'element' && ['sheetCalcPr', 'sheetProtection', 'protectedRanges', 'scenarios', 'autoFilter', 'sortState', 'dataConsolidate', 'customSheetViews', 'mergeCells', 'phoneticPr', 'conditionalFormatting', 'dataValidations', 'hyperlinks', 'printOptions', 'pageMargins', 'pageSetup', 'headerFooter', 'drawing', 'legacyDrawing', 'tableParts', 'extLst'].includes(localName(c.name)));
    root.children.splice(index < 0 ? root.children.length : index, 0, sheetData);
  }

  for (const draft of followers) {
    const si = draft.f?.attrs.find((a) => a[0] === 'si')?.[1] ?? '';
    const master = shared.get(si);
    if (master === undefined) {
      malformed(part, 'a shared formula has no master cell');
    }
    draft.formula = moveFormula(master.text, master, draft);
  }
  for (const area of arrayAreas) {
    for (let r = area.top; r <= area.bottom; r++) {
      const row = cells[r];
      for (let c = area.left; c <= area.right && row !== undefined; c++) {
        const member = row[c] as DraftCell | null | undefined;
        if (member !== null && member !== undefined && member.f === undefined) {
          member.formula = ARRAY_MEMBER_FORMULA;
        }
      }
    }
  }

  const rels = pkg.rels(part);
  const pivotAreas: Area[] = [];
  for (const rel of rels.filter((r) => r.type === REL.pivotTable && !r.external && pkg.has(r.target))) {
    const location = childNamed(pkg.xml(rel.target), 'location');
    const area = parseArea(location === undefined ? undefined : getAttr(location, 'ref'));
    if (area !== undefined && location !== undefined) {
      const pageRows = numberAttr(location, 'rowPageCount');
      pivotAreas.push({ ...area, top: pageRows > 0 ? Math.max(0, area.top - pageRows - 1) : area.top });
    }
  }
  const tables: TableInfo[] = [];
  for (const rel of rels.filter((r) => r.type === REL.table && !r.external && pkg.has(r.target))) {
    const table = pkg.xml(rel.target);
    const ref = parseArea(getAttr(table, 'ref'));
    if (ref !== undefined) {
      tables.push({ part: rel.target, name: getAttr(table, 'name') ?? getAttr(table, 'displayName') ?? '', ref });
    }
  }

  let modelRows: readonly Row[] = cells;
  if (pivotAreas.length > 0) {
    modelRows = cells.map((row, r) => {
      const hits = pivotAreas.filter((a) => r >= a.top && r <= a.bottom);
      if (hits.length === 0) {
        return row;
      }
      return row.map((c, col) => (hits.some((a) => col >= a.left && col <= a.right) ? null : c));
    });
  }

  return {
    name: entry.name,
    sheetId: entry.sheetId,
    part,
    relId: entry.relId,
    dom: root,
    sheetData,
    cells,
    rowAttrs,
    model: { sheetId: entry.sheetId, name: entry.name, rows: modelRows },
    sharedStringRefs,
    pivotAreas,
    arrayAreas,
    tables,
    rels,
  };
}

