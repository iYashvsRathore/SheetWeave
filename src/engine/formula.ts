/**
 * Formula reference handling: A1 ↔ relative R1C1 conversion and a token scanner for rewriting.
 *
 * The engine compares formulas in R1C1 form, so a formula copied down a column (`D2*0.2`, `D3*0.2`)
 * compares equal. The scanner also lets the writer re-target references when rows and columns move.
 * Only references are rewritten. Strings, structured references, error literals and function names are
 * copied verbatim. Nothing is evaluated.
 */

export const MAX_ROWS = 1_048_576;
export const MAX_COLUMNS = 16_384;

/** 0-based cell position. */
export interface CellPosition {
  readonly row: number;
  readonly col: number;
}

/** A resolved coordinate: an absolute 0-based index, and whether the reference was written as absolute (`$`). */
export interface Coord {
  readonly absolute: boolean;
  readonly index: number;
}

export interface CellCoords {
  readonly row: Coord;
  readonly col: Coord;
}

export type Reference =
  | { readonly kind: 'cell'; readonly row: Coord; readonly col: Coord }
  | { readonly kind: 'area'; readonly from: CellCoords; readonly to: CellCoords }
  | { readonly kind: 'rows'; readonly from: Coord; readonly to: Coord }
  | { readonly kind: 'cols'; readonly from: Coord; readonly to: Coord };

/** A sheet prefix such as `Orders!`, `'My sheet'!`, `[1]Sheet1!`, `Jan:Mar!` or `[1]!`. */
export interface SheetPrefix {
  /** The prefix as written, including the `!`. */
  readonly text: string;
  /** Contents of the `[...]` external workbook index, when present. */
  readonly external: string | undefined;
  /** Unquoted sheet name; `undefined` for a workbook-level external name (`[1]!Name`). */
  readonly sheet: string | undefined;
  /** Last sheet of a 3D reference (`Jan:Mar!A1`). */
  readonly lastSheet: string | undefined;
}

export type FormulaToken =
  | { readonly kind: 'reference'; readonly prefix: SheetPrefix | undefined; readonly reference: Reference }
  | { readonly kind: 'name'; readonly prefix: SheetPrefix | undefined; readonly name: string }
  | { readonly kind: 'structured'; readonly table: string };

interface Parsed {
  readonly ref: Reference;
  readonly end: number;
}

type RefParser = (text: string, at: number) => Parsed | undefined;

export function columnLetters(col: number): string {
  let n = col + 1;
  let letters = '';
  while (n > 0) {
    const remainder = (n - 1) % 26;
    letters = String.fromCharCode(65 + remainder) + letters;
    n = Math.floor((n - 1) / 26);
  }
  return letters;
}

/** 0-based column index of `letters`, or -1 when they are not a valid column. */
export function columnIndex(letters: string): number {
  let n = 0;
  for (const ch of letters.toUpperCase()) {
    const code = ch.charCodeAt(0) - 64;
    if (code < 1 || code > 26) {
      return -1;
    }
    n = n * 26 + code;
  }
  return n >= 1 && n <= MAX_COLUMNS ? n - 1 : -1;
}

export function cellReference(position: CellPosition): string {
  return `${columnLetters(position.col)}${position.row + 1}`;
}

/** Parses `A1` or `A1:B2` (no `$`, no sheet) into 0-based positions, or `undefined`. */
export function parseRange(text: string): { from: CellPosition; to: CellPosition } | undefined {
  const match = /^([A-Za-z]{1,3})(\d{1,7})(?::([A-Za-z]{1,3})(\d{1,7}))?$/.exec(text.replace(/\$/g, ''));
  if (match === null) {
    return undefined;
  }
  const from = { row: Number(match[2]) - 1, col: columnIndex(match[1] as string) };
  const to = match[3] === undefined ? from : { row: Number(match[4]) - 1, col: columnIndex(match[3]) };
  const valid = (p: CellPosition): boolean => p.col >= 0 && p.row >= 0 && p.row < MAX_ROWS;
  return valid(from) && valid(to) ? { from, to } : undefined;
}

const WORD_CHAR = /[\p{L}\p{N}_.\\?$]/u;
const ERROR_LITERAL = /#(?:NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|GETTING_DATA|SPILL!|CALC!|FIELD!|BLOCKED!|CONNECT!|BUSY!|UNKNOWN!|PYTHON!|EXTERNAL!)/iy;

const A1_CELL = /(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})/y;
const A1_COLS = /(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})/y;
const A1_ROWS = /(\$?)(\d{1,7}):(\$?)(\d{1,7})/y;
const R1C1_PART = String.raw`(?:\[(-?\d+)\]|(\d+))?`;
const R1C1_CELL = new RegExp(`R${R1C1_PART}C${R1C1_PART}`, 'iy');
const R1C1_ROWS = new RegExp(`R${R1C1_PART}:R${R1C1_PART}`, 'iy');
const R1C1_COLS = new RegExp(`C${R1C1_PART}:C${R1C1_PART}`, 'iy');

function isWordChar(ch: string | undefined): boolean {
  return ch !== undefined && WORD_CHAR.test(ch);
}

/** A reference must not run into a name, a function call, a sheet prefix or a structured reference. */
function endsCleanly(text: string, end: number): boolean {
  const next = text[end];
  return !isWordChar(next) && next !== '(' && next !== '!' && next !== '[';
}

function match(pattern: RegExp, text: string, at: number): RegExpExecArray | null {
  pattern.lastIndex = at;
  const result = pattern.exec(text);
  return result !== null && endsCleanly(text, pattern.lastIndex) ? result : null;
}

function a1Row(dollar: string | undefined, digits: string | undefined): Coord | undefined {
  const row = Number(digits) - 1;
  return row >= 0 && row < MAX_ROWS ? { absolute: dollar === '$', index: row } : undefined;
}

function a1Col(dollar: string | undefined, letters: string | undefined): Coord | undefined {
  const col = columnIndex(letters ?? '');
  return col >= 0 ? { absolute: dollar === '$', index: col } : undefined;
}

const parseA1: RefParser = (text, at) => {
  const cell = match(A1_CELL, text, at);
  if (cell !== null) {
    const col = a1Col(cell[1], cell[2]);
    const row = a1Row(cell[3], cell[4]);
    if (col !== undefined && row !== undefined) {
      return { ref: { kind: 'cell', row, col }, end: at + cell[0].length };
    }
    return undefined;
  }
  const cols = match(A1_COLS, text, at);
  if (cols !== null) {
    const from = a1Col(cols[1], cols[2]);
    const to = a1Col(cols[3], cols[4]);
    return from !== undefined && to !== undefined ? { ref: { kind: 'cols', from, to }, end: at + cols[0].length } : undefined;
  }
  const rows = match(A1_ROWS, text, at);
  if (rows !== null) {
    const from = a1Row(rows[1], rows[2]);
    const to = a1Row(rows[3], rows[4]);
    return from !== undefined && to !== undefined ? { ref: { kind: 'rows', from, to }, end: at + rows[0].length } : undefined;
  }
  return undefined;
};

function r1c1Coord(relative: string | undefined, absolute: string | undefined, origin: number): Coord {
  if (absolute !== undefined) {
    return { absolute: true, index: Number(absolute) - 1 };
  }
  return { absolute: false, index: origin + Number(relative ?? '0') };
}

function r1c1Parser(position: CellPosition): RefParser {
  return (text, at) => {
    const cell = match(R1C1_CELL, text, at);
    if (cell !== null) {
      const row = r1c1Coord(cell[1], cell[2], position.row);
      const col = r1c1Coord(cell[3], cell[4], position.col);
      return { ref: { kind: 'cell', row, col }, end: at + cell[0].length };
    }
    const rows = match(R1C1_ROWS, text, at);
    if (rows !== null) {
      const from = r1c1Coord(rows[1], rows[2], position.row);
      const to = r1c1Coord(rows[3], rows[4], position.row);
      return { ref: { kind: 'rows', from, to }, end: at + rows[0].length };
    }
    const cols = match(R1C1_COLS, text, at);
    if (cols !== null) {
      const from = r1c1Coord(cols[1], cols[2], position.col);
      const to = r1c1Coord(cols[3], cols[4], position.col);
      return { ref: { kind: 'cols', from, to }, end: at + cols[0].length };
    }
    return undefined;
  };
}

/** Parses a reference and joins `cell:cell` into one area. */
function parseReference(parse: RefParser, text: string, at: number): Parsed | undefined {
  const first = parse(text, at);
  if (first?.ref.kind !== 'cell' || text[first.end] !== ':') {
    return first;
  }
  const second = parse(text, first.end + 1);
  if (second?.ref.kind !== 'cell') {
    return first;
  }
  return { ref: { kind: 'area', from: first.ref, to: second.ref }, end: second.end };
}

/** Index just past a quoted run starting at `start`, where a doubled quote is an escaped quote. */
function skipQuoted(text: string, start: number, quote: string): number {
  let i = start + 1;
  while (i < text.length) {
    if (text[i] === quote) {
      if (text[i + 1] === quote) {
        i += 2;
        continue;
      }
      return i + 1;
    }
    i++;
  }
  return text.length;
}

/** Index just past a balanced `[...]` group. Inside structured references `'` escapes the next character. */
function skipBrackets(text: string, start: number): number {
  let depth = 0;
  let i = start;
  while (i < text.length) {
    const ch = text[i];
    if (ch === "'") {
      i += 2;
      continue;
    }
    if (ch === '[') {
      depth++;
    } else if (ch === ']') {
      depth--;
      if (depth === 0) {
        return i + 1;
      }
    }
    i++;
  }
  return text.length;
}

function skipWord(text: string, start: number): number {
  let end = start;
  while (isWordChar(text[end])) {
    end++;
  }
  return end;
}

/** A sheet name segment at `at`: quoted or a bare word. Returns its unquoted text and end. */
function sheetSegment(text: string, at: number): { name: string; end: number } | undefined {
  if (text[at] === "'") {
    const end = skipQuoted(text, at, "'");
    return { name: text.slice(at + 1, end - 1).replace(/''/g, "'"), end };
  }
  if (isWordChar(text[at])) {
    const end = skipWord(text, at);
    return { name: text.slice(at, end), end };
  }
  return undefined;
}

/** Recognises a sheet prefix starting at `at`; `undefined` when the text there is not one. */
function parsePrefix(text: string, at: number): { prefix: SheetPrefix; end: number } | undefined {
  let i = at;
  let external: string | undefined;
  if (text[i] === '[') {
    const close = skipBrackets(text, i);
    external = text.slice(i + 1, close - 1);
    i = close;
    if (text[i] === '!') {
      return { prefix: { text: text.slice(at, i + 1), external, sheet: undefined, lastSheet: undefined }, end: i + 1 };
    }
  }
  const first = sheetSegment(text, i);
  if (first === undefined) {
    return undefined;
  }
  let sheet = first.name;
  if (text[i] === "'" && external === undefined && sheet.startsWith('[')) {
    const close = sheet.indexOf(']');
    if (close > 0) {
      external = sheet.slice(1, close);
      sheet = sheet.slice(close + 1);
    }
  }
  i = first.end;
  let lastSheet: string | undefined;
  if (text[i] === ':') {
    const second = sheetSegment(text, i + 1);
    if (second === undefined || text[second.end] !== '!') {
      return undefined;
    }
    lastSheet = second.name;
    i = second.end;
  }
  if (text[i] !== '!') {
    return undefined;
  }
  return { prefix: { text: text.slice(at, i + 1), external, sheet, lastSheet }, end: i + 1 };
}

const RESERVED_WORDS = new Set(['TRUE', 'FALSE']);

function isNameStart(ch: string | undefined): boolean {
  return ch !== undefined && /[\p{L}_\\]/u.test(ch);
}

/**
 * Walks a formula and passes every reference, name and structured reference to `onToken`, which
 * returns the text to write in its place (`original` keeps it).
 */
function scan(formula: string, parse: RefParser, onToken: (token: FormulaToken, original: string) => string): string {
  let out = '';
  let i = 0;
  // After a prefix, the reference or name that follows belongs to it.
  const afterPrefix = (prefix: SheetPrefix, prefixEnd: number, start: number): number => {
    const parsed = parseReference(parse, formula, prefixEnd);
    if (parsed !== undefined) {
      out += onToken({ kind: 'reference', prefix, reference: parsed.ref }, formula.slice(start, parsed.end));
      return parsed.end;
    }
    const end = skipWord(formula, prefixEnd);
    if (end > prefixEnd && formula[end] !== '(') {
      out += onToken({ kind: 'name', prefix, name: formula.slice(prefixEnd, end) }, formula.slice(start, end));
      return end;
    }
    out += formula.slice(start, prefixEnd);
    return prefixEnd;
  };
  while (i < formula.length) {
    const ch = formula[i] as string;
    if (ch === '"') {
      const end = skipQuoted(formula, i, '"');
      out += formula.slice(i, end);
      i = end;
      continue;
    }
    if (ch === "'" || ch === '[') {
      const prefix = parsePrefix(formula, i);
      if (prefix !== undefined) {
        i = afterPrefix(prefix.prefix, prefix.end, i);
        continue;
      }
      const end = ch === "'" ? skipQuoted(formula, i, "'") : skipBrackets(formula, i);
      out += formula.slice(i, end);
      i = end;
      continue;
    }
    if (ch === '#') {
      ERROR_LITERAL.lastIndex = i;
      const error = ERROR_LITERAL.exec(formula);
      const end = error === null ? i + 1 : ERROR_LITERAL.lastIndex;
      out += formula.slice(i, end);
      i = end;
      continue;
    }
    if (isWordChar(ch)) {
      const parsed = parseReference(parse, formula, i);
      if (parsed !== undefined) {
        out += onToken({ kind: 'reference', prefix: undefined, reference: parsed.ref }, formula.slice(i, parsed.end));
        i = parsed.end;
        continue;
      }
      const prefix = parsePrefix(formula, i);
      if (prefix !== undefined) {
        i = afterPrefix(prefix.prefix, prefix.end, i);
        continue;
      }
      const end = skipWord(formula, i);
      const word = formula.slice(i, end);
      const next = formula[end];
      if (next === '[') {
        const close = skipBrackets(formula, end);
        out += onToken({ kind: 'structured', table: word }, formula.slice(i, close));
        i = close;
        continue;
      }
      if (next !== '(' && isNameStart(ch) && !RESERVED_WORDS.has(word.toUpperCase())) {
        out += onToken({ kind: 'name', prefix: undefined, name: word }, word);
      } else {
        out += word;
      }
      i = end;
      continue;
    }
    out += ch;
    i++;
  }
  return out;
}

/** Rewrites the tokens of an A1 formula. `onToken` returns the replacement text. */
export function transformFormula(formula: string, onToken: (token: FormulaToken, original: string) => string): string {
  return scan(formula, parseA1, onToken);
}

/** Every token of an A1 formula, in order. */
export function formulaTokens(formula: string): FormulaToken[] {
  const tokens: FormulaToken[] = [];
  scan(formula, parseA1, (token, original) => {
    tokens.push(token);
    return original;
  });
  return tokens;
}

function relative(letter: string, offset: number): string {
  return offset === 0 ? letter : `${letter}[${offset}]`;
}

/**
 * Converts an A1 formula at `at` to relative R1C1. `mapColumn` maps this sheet's column indexes to
 * another column space (the engine's unified columns) for references without a sheet prefix, so an
 * inserted column does not change formulas that refer across it.
 */
export function toR1C1(formula: string, at: CellPosition, mapColumn?: (col: number) => number): string {
  return transformFormula(formula, (token, original) => {
    if (token.kind !== 'reference') {
      return original;
    }
    const qualified = token.prefix !== undefined;
    const map = qualified || mapColumn === undefined ? (c: number): number => c : mapColumn;
    const originCol = map(at.col);
    const row = (c: Coord): string => (c.absolute ? `R${c.index + 1}` : relative('R', c.index - at.row));
    const col = (c: Coord): string => (c.absolute ? `C${map(c.index) + 1}` : relative('C', map(c.index) - originCol));
    const ref = token.reference;
    let text: string;
    switch (ref.kind) {
      case 'cell':
        text = row(ref.row) + col(ref.col);
        break;
      case 'area':
        text = `${row(ref.from.row)}${col(ref.from.col)}:${row(ref.to.row)}${col(ref.to.col)}`;
        break;
      case 'rows':
        text = `${row(ref.from)}:${row(ref.to)}`;
        break;
      case 'cols':
        text = `${col(ref.from)}:${col(ref.to)}`;
        break;
    }
    return (token.prefix?.text ?? '') + text;
  });
}

function a1RowText(c: Coord): string | undefined {
  return c.index >= 0 && c.index < MAX_ROWS ? `${c.absolute ? '$' : ''}${c.index + 1}` : undefined;
}

function a1ColText(c: Coord): string | undefined {
  return c.index >= 0 && c.index < MAX_COLUMNS ? `${c.absolute ? '$' : ''}${columnLetters(c.index)}` : undefined;
}

/** A1 text of a reference, or `undefined` when a coordinate is off the sheet. */
export function formatReference(ref: Reference): string | undefined {
  const parts =
    ref.kind === 'cell'
      ? [a1ColText(ref.col), a1RowText(ref.row)]
      : ref.kind === 'area'
        ? [a1ColText(ref.from.col), a1RowText(ref.from.row), ':', a1ColText(ref.to.col), a1RowText(ref.to.row)]
        : ref.kind === 'rows'
          ? [a1RowText(ref.from), ':', a1RowText(ref.to)]
          : [a1ColText(ref.from), ':', a1ColText(ref.to)];
  return parts.includes(undefined) ? undefined : parts.join('');
}

/** Converts a relative R1C1 formula to A1 at `at`. References that fall off the sheet become `#REF!`. */
export function fromR1C1(formula: string, at: CellPosition): string {
  return scan(formula, r1c1Parser(at), (token, original) => {
    if (token.kind !== 'reference') {
      return original;
    }
    return (token.prefix?.text ?? '') + (formatReference(token.reference) ?? '#REF!');
  });
}

/** Rewrites an A1 formula written for `from` so that it applies at `to`, as Excel does when it copies a cell. */
export function moveFormula(formula: string, from: CellPosition, to: CellPosition): string {
  return fromR1C1(toR1C1(formula, from), to);
}

/** A sheet name as it must appear in a formula prefix (quoted when Excel would quote it). */
export function quoteSheetName(name: string): string {
  const plain = /^[\p{L}_\\][\p{L}\p{N}_.]*$/u.test(name) && !/^[A-Za-z]{1,3}\d+$/.test(name) && !/^(?:R\d*C\d*|R|C)$/i.test(name) && !RESERVED_WORDS.has(name.toUpperCase());
  return plain ? name : `'${name.replace(/'/g, "''")}'`;
}
