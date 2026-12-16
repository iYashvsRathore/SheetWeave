import { displayText, headerKey, sheetWidth } from './cells';
import type { Row, Side, Version } from './model';
import { diffSequences, Interner, type Matches } from './sequenceDiff';

/**
 * Column alignment. Versions with the same width are matched by position, so an edited header is a
 * row change. When widths differ, columns are matched by header text (a longest common subsequence,
 * so blank or repeated headers keep their order), which lets an inserted column leave every other
 * column matched.
 */
export interface UnifiedColumn {
  readonly index: number;
  readonly base: number | undefined;
  readonly current: number | undefined;
  readonly incoming: number | undefined;
  /** Header text from the first version that has the column (current, incoming, base). */
  readonly header: string;
}

export interface ColumnAlignment {
  readonly columns: readonly UnifiedColumn[];
  /** Columns that a side removed at one position and added at another under the same header. */
  readonly moved: readonly { readonly side: Side; readonly header: string; readonly column: number }[];
  /** For each version, its column index → unified index. */
  readonly toUnified: Readonly<Record<Version, readonly number[]>>;
}

export type VersionRows = Partial<Record<Version, readonly Row[]>>;

interface Columns {
  readonly width: number;
  readonly keys: readonly string[];
  readonly texts: readonly string[];
}

function describe(rows: readonly Row[] | undefined): Columns | undefined {
  if (rows === undefined) {
    return undefined;
  }
  const width = sheetWidth(rows);
  const header = rows[0] ?? [];
  const keys: string[] = [];
  const texts: string[] = [];
  for (let c = 0; c < width; c++) {
    keys.push(headerKey(header[c]));
    texts.push(displayText(header[c]).trim());
  }
  return { width, keys, texts };
}

/** Pairs columns of `a` and `b`: by position when widths are equal, otherwise by header text. */
function matchColumns(a: Columns, b: Columns, interner: Interner): Matches {
  if (a.width === b.width) {
    const same = Array.from({ length: a.width }, (_, i) => i);
    return { a: same, b: same };
  }
  return diffSequences(
    a.keys.map((k) => interner.id(k)),
    b.keys.map((k) => interner.id(k)),
  );
}

/** Interleaves two lists given their matched pairs: unmatched `a` items, then unmatched `b` items, then each pair. */
function interleave(aItems: readonly number[], bItems: readonly number[], matches: Matches): [number | undefined, number | undefined][] {
  const out: [number | undefined, number | undefined][] = [];
  let ai = 0;
  let bi = 0;
  const flush = (aUntil: number, bUntil: number): void => {
    for (; ai < aUntil; ai++) {
      out.push([aItems[ai], undefined]);
    }
    for (; bi < bUntil; bi++) {
      out.push([undefined, bItems[bi]]);
    }
  };
  matches.a.forEach((am, k) => {
    const bm = matches.b[k] as number;
    flush(am, bm);
    out.push([aItems[ai++], bItems[bi++]]);
  });
  flush(aItems.length, bItems.length);
  return out;
}

export function alignColumns(versions: VersionRows): ColumnAlignment {
  const interner = new Interner();
  const base = describe(versions.base);
  const current = describe(versions.current);
  const incoming = describe(versions.incoming);
  const unified: { base?: number; current?: number; incoming?: number }[] = [];
  const moved: { side: Side; header: string; column: number }[] = [];

  if (base === undefined) {
    if (current !== undefined && incoming !== undefined) {
      const matches = matchColumns(current, incoming, interner);
      const all = (width: number): number[] => Array.from({ length: width }, (_, i) => i);
      for (const [c, i] of interleave(all(current.width), all(incoming.width), matches)) {
        unified.push({ ...(c === undefined ? {} : { current: c }), ...(i === undefined ? {} : { incoming: i }) });
      }
    } else {
      const only = current ?? incoming;
      const side: Side = current === undefined ? 'incoming' : 'current';
      for (let c = 0; c < (only?.width ?? 0); c++) {
        unified.push({ [side]: c });
      }
    }
  } else {
    // Columns each side inserted before base column g (g = base width means at the end).
    const gaps: Record<Side, number[][]> = {
      current: Array.from({ length: base.width + 1 }, () => []),
      incoming: Array.from({ length: base.width + 1 }, () => []),
    };
    const baseToSide: Record<Side, Map<number, number>> = { current: new Map(), incoming: new Map() };
    for (const [side, columns] of [['current', current], ['incoming', incoming]] as const) {
      if (columns === undefined) {
        continue;
      }
      const matches = matchColumns(base, columns, interner);
      const sideToBase = new Map<number, number>();
      matches.a.forEach((b, k) => {
        baseToSide[side].set(b, matches.b[k] as number);
        sideToBase.set(matches.b[k] as number, b);
      });
      let gap = 0;
      for (let c = 0; c < columns.width; c++) {
        const b = sideToBase.get(c);
        if (b === undefined) {
          (gaps[side][gap] as number[]).push(c);
        } else {
          gap = b + 1;
        }
      }
      const deleted = new Set(base.keys.filter((k, b) => k !== '' && !baseToSide[side].has(b)));
      for (let c = 0; c < columns.width; c++) {
        const key = columns.keys[c] as string;
        if (!sideToBase.has(c) && deleted.has(key)) {
          moved.push({ side, header: columns.texts[c] as string, column: c });
        }
      }
    }
    for (let g = 0; g <= base.width; g++) {
      const currentAdded = gaps.current[g] as number[];
      const incomingAdded = gaps.incoming[g] as number[];
      const matches =
        current === undefined || incoming === undefined
          ? { a: [], b: [] }
          : diffSequences(
              currentAdded.map((c) => interner.id(`h${current.keys[c] ?? ''}`)),
              incomingAdded.map((c) => interner.id(`h${incoming.keys[c] ?? ''}`)),
            );
      for (const [c, i] of interleave(currentAdded, incomingAdded, matches)) {
        unified.push({ ...(c === undefined ? {} : { current: c }), ...(i === undefined ? {} : { incoming: i }) });
      }
      if (g < base.width) {
        const c = baseToSide.current.get(g);
        const i = baseToSide.incoming.get(g);
        unified.push({ base: g, ...(c === undefined ? {} : { current: c }), ...(i === undefined ? {} : { incoming: i }) });
      }
    }
  }

  const toUnified: Record<Version, number[]> = { base: [], current: [], incoming: [] };
  const columns = unified.map((u, index): UnifiedColumn => {
    for (const version of ['base', 'current', 'incoming'] as const) {
      const col = u[version];
      if (col !== undefined) {
        toUnified[version][col] = index;
      }
    }
    const header =
      (u.current === undefined ? undefined : current?.texts[u.current]) ??
      (u.incoming === undefined ? undefined : incoming?.texts[u.incoming]) ??
      (u.base === undefined ? undefined : base?.texts[u.base]) ??
      '';
    return { index, base: u.base, current: u.current, incoming: u.incoming, header };
  });
  return { columns, moved, toUnified };
}
