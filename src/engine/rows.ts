import { diffSequences } from './sequenceDiff';

/**
 * Row alignment of one side against the base. Rows are compared through precomputed keys:
 * `rowIds` identify identical rows, `alignIds` are what the diff aligns (row ids, or key-column ids
 * when the user chose a key column). Identical aligned rows are anchors; everything between two
 * anchors is a change region. Inside a region, rows are linked to the base row they modify: by key
 * in key mode, or by cell similarity otherwise.
 */
export interface RowKeys {
  readonly rowIds: Int32Array;
  readonly alignIds: Int32Array;
  /** Per row, the comparison key of each compared column. */
  readonly cellKeys: readonly (readonly string[])[];
}

export interface Region {
  readonly baseStart: number;
  readonly baseEnd: number;
  readonly sideStart: number;
  readonly sideEnd: number;
}

export interface SideAlignment {
  /** Side row linked to each base row (identical or modified), or -1 when the side deleted it. */
  readonly baseToSide: Int32Array;
  /** Base row linked to each side row, or -1 when the side added it. */
  readonly sideToBase: Int32Array;
  /** 1 when the side row is linked to an identical base row. */
  readonly identical: Uint8Array;
  readonly regions: readonly Region[];
}

/** How far ahead to look for a similar row when pairing modified rows. */
const PAIRING_WINDOW = 50;

export function similarRows(a: readonly string[], b: readonly string[]): boolean {
  let total = 0;
  let equal = 0;
  const width = Math.max(a.length, b.length);
  for (let c = 0; c < width; c++) {
    const x = a[c] ?? '';
    const y = b[c] ?? '';
    if (x === '' && y === '') {
      continue;
    }
    total++;
    if (x === y) {
      equal++;
    }
  }
  return total > 0 && equal * 2 >= total;
}

export function alignSide(base: RowKeys, side: RowKeys, keyMode: boolean): SideAlignment {
  const baseCount = base.rowIds.length;
  const sideCount = side.rowIds.length;
  const baseToSide = new Int32Array(baseCount).fill(-1);
  const sideToBase = new Int32Array(sideCount).fill(-1);
  const identical = new Uint8Array(sideCount);
  const regions: Region[] = [];
  const link = (b: number, s: number): void => {
    baseToSide[b] = s;
    sideToBase[s] = b;
  };

  const matches = diffSequences(base.alignIds, side.alignIds);
  let pending: [number, number][] = [];
  let baseStart = 0;
  let sideStart = 0;
  const closeRegion = (baseEnd: number, sideEnd: number): void => {
    if (baseEnd > baseStart || sideEnd > sideStart) {
      regions.push({ baseStart, baseEnd, sideStart, sideEnd });
      if (keyMode) {
        for (const [b, s] of pending) {
          link(b, s);
        }
      } else {
        pairSimilar(base, side, baseStart, baseEnd, sideStart, sideEnd, link);
      }
    }
    pending = [];
  };
  matches.a.forEach((b, k) => {
    const s = matches.b[k] as number;
    if (base.rowIds[b] !== side.rowIds[s]) {
      pending.push([b, s]);
      return;
    }
    closeRegion(b, s);
    link(b, s);
    identical[s] = 1;
    baseStart = b + 1;
    sideStart = s + 1;
  });
  closeRegion(baseCount, sideCount);
  return { baseToSide, sideToBase, identical, regions };
}

function pairSimilar(base: RowKeys, side: RowKeys, baseStart: number, baseEnd: number, sideStart: number, sideEnd: number, link: (b: number, s: number) => void): void {
  let next = sideStart;
  for (let b = baseStart; b < baseEnd && next < sideEnd; b++) {
    const limit = Math.min(sideEnd, next + PAIRING_WINDOW);
    for (let s = next; s < limit; s++) {
      if (similarRows(base.cellKeys[b] ?? [], side.cellKeys[s] ?? [])) {
        link(b, s);
        next = s + 1;
        break;
      }
    }
  }
}
