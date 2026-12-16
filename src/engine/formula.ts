/**
 * Formula reference conversion between A1 and relative R1C1 notation.
 *
 * The engine compares formulas in R1C1 form, so a formula copied down a column (`D2*0.2`, `D3*0.2`)
 * compares equal. The same conversion expands shared formulas and lets the writer re-emit a formula
 * at another position. Only references are rewritten. Strings, quoted sheet names, structured
 * references, external workbook indexes and error literals are copied verbatim. Nothing is evaluated.
 */

export const MAX_ROWS = 1_048_576;
export const MAX_COLUMNS = 16_384;

/** 0-based cell position. */
export interface CellPosition {
  readonly row: number;
  readonly col: number;
}

/** A resolved coordinate: an absolute 0-based index, and whether the reference was written as absolute. */
interface Coord {
  readonly absolute: boolean;
  readonly index: number;
}

type Ref =
  | { readonly kind: 'cell'; readonly row: Coord; readonly col: Coord }
  | { readonly kind: 'rows'; readonly from: Coord; readonly to: Coord }
  | { readonly kind: 'cols'; readonly from: Coord; readonly to: Coord };

interface Parsed {
  readonly ref: Ref;
  readonly end: number;
}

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

function parseA1(text: string, at: number): Parsed | undefined {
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
}

function r1c1Coord(relative: string | undefined, absolute: string | undefined, origin: number): Coord {
  if (absolute !== undefined) {
    return { absolute: true, index: Number(absolute) - 1 };
  }
  return { absolute: false, index: origin + Number(relative ?? '0') };
}

function parseR1C1(text: string, at: number, position: CellPosition): Parsed | undefined {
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

/**
 * Walks a formula and replaces every reference with `emit(ref, qualified)`. `qualified` is true when
 * the reference is prefixed by a sheet name (`Orders!A1`, `'My sheet'!A1:B2`).
 */
function rewrite(formula: string, parse: (text: string, at: number) => Parsed | undefined, emit: (ref: Ref, qualified: boolean) => string): string {
  let out = '';
  let i = 0;
  let qualified = false;
  while (i < formula.length) {
    const ch = formula[i] as string;
    if (ch === '"') {
      const end = skipQuoted(formula, i, '"');
      out += formula.slice(i, end);
      i = end;
      qualified = false;
      continue;
    }
    if (ch === "'") {
      const end = skipQuoted(formula, i, "'");
      const prefix = formula[end] === '!';
      out += formula.slice(i, prefix ? end + 1 : end);
      i = prefix ? end + 1 : end;
      qualified = prefix;
      continue;
    }
    if (ch === '[') {
      const end = skipBrackets(formula, i);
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
      qualified = false;
      continue;
    }
    if (isWordChar(ch)) {
      const parsed = parse(formula, i);
      if (parsed !== undefined) {
        out += emit(parsed.ref, qualified);
        i = parsed.end;
        // The second half of `Orders!A2:A9` belongs to the same sheet.
        qualified = qualified && formula[i] === ':';
        continue;
      }
      let end = i + 1;
      while (isWordChar(formula[end])) {
        end++;
      }
      const prefix = formula[end] === '!';
      out += formula.slice(i, prefix ? end + 1 : end);
      i = prefix ? end + 1 : end;
      qualified = prefix;
      continue;
    }
    out += ch;
    i++;
    if (ch !== ':') {
      qualified = false;
    }
  }
  return out;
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
  return rewrite(formula, parseA1, (ref, qualified) => {
    const map = qualified || mapColumn === undefined ? (c: number): number => c : mapColumn;
    const originCol = map(at.col);
    const row = (c: Coord): string => (c.absolute ? `R${c.index + 1}` : relative('R', c.index - at.row));
    const col = (c: Coord): string => (c.absolute ? `C${map(c.index) + 1}` : relative('C', map(c.index) - originCol));
    switch (ref.kind) {
      case 'cell':
        return row(ref.row) + col(ref.col);
      case 'rows':
        return `${row(ref.from)}:${row(ref.to)}`;
      case 'cols':
        return `${col(ref.from)}:${col(ref.to)}`;
    }
  });
}

/** Converts a relative R1C1 formula to A1 at `at`. References that fall off the sheet become `#REF!`. */
export function fromR1C1(formula: string, at: CellPosition): string {
  return rewrite(
    formula,
    (text, i) => parseR1C1(text, i, at),
    (ref) => {
      const row = (c: Coord): string | undefined => (c.index >= 0 && c.index < MAX_ROWS ? `${c.absolute ? '$' : ''}${c.index + 1}` : undefined);
      const col = (c: Coord): string | undefined => (c.index >= 0 && c.index < MAX_COLUMNS ? `${c.absolute ? '$' : ''}${columnLetters(c.index)}` : undefined);
      const parts =
        ref.kind === 'cell' ? [col(ref.col), row(ref.row)] : ref.kind === 'rows' ? [row(ref.from), ':', row(ref.to)] : [col(ref.from), ':', col(ref.to)];
      return parts.includes(undefined) ? '#REF!' : parts.join('');
    },
  );
}

/** Rewrites an A1 formula written for `from` so that it applies at `to`, as Excel does when it copies a cell. */
export function moveFormula(formula: string, from: CellPosition, to: CellPosition): string {
  return fromR1C1(toR1C1(formula, from), to);
}
