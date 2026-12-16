/**
 * Sequence alignment for rows and headers. Elements are integer ids (equal id = equal element).
 *
 * Histogram diff (as in JGit and `git diff --histogram`) splits the problem on the longest run around
 * the least frequent common element. Regions without such an anchor fall back to Myers' O(ND) diff
 * with an edit budget. When the budget runs out the region is reported as replaced, which is coarse
 * but never wrong.
 */

export interface Matches {
  /** Matched indexes in `a`, ascending. */
  readonly a: readonly number[];
  /** Matched indexes in `b`, ascending and parallel to `a`. */
  readonly b: readonly number[];
}

/** Elements that occur more often than this in a region are not used as anchors. */
const MAX_CHAIN = 64;
/** Edit budget for one Myers region. */
export const DEFAULT_MYERS_LIMIT = 1000;

interface Run {
  readonly aStart: number;
  readonly aEnd: number;
  readonly bStart: number;
  readonly bEnd: number;
}

export function diffSequences(a: ArrayLike<number>, b: ArrayLike<number>, myersLimit = DEFAULT_MYERS_LIMIT): Matches {
  const pairs: [number, number][] = [];
  const stack: [number, number, number, number][] = [[0, a.length, 0, b.length]];
  for (let region = stack.pop(); region !== undefined; region = stack.pop()) {
    let [aLo, aHi, bLo, bHi] = region;
    while (aLo < aHi && bLo < bHi && a[aLo] === b[bLo]) {
      pairs.push([aLo++, bLo++]);
    }
    while (aLo < aHi && bLo < bHi && a[aHi - 1] === b[bHi - 1]) {
      pairs.push([--aHi, --bHi]);
    }
    if (aLo >= aHi || bLo >= bHi) {
      continue;
    }
    const run = longestRareRun(a, b, aLo, aHi, bLo, bHi);
    if (run === undefined) {
      myers(a, b, aLo, aHi, bLo, bHi, myersLimit, pairs);
      continue;
    }
    for (let k = 0; k < run.aEnd - run.aStart; k++) {
      pairs.push([run.aStart + k, run.bStart + k]);
    }
    stack.push([aLo, run.aStart, bLo, run.bStart], [run.aEnd, aHi, run.bEnd, bHi]);
  }
  pairs.sort((x, y) => x[0] - y[0]);
  return { a: pairs.map((p) => p[0]), b: pairs.map((p) => p[1]) };
}

function longestRareRun(a: ArrayLike<number>, b: ArrayLike<number>, aLo: number, aHi: number, bLo: number, bHi: number): Run | undefined {
  const positions = new Map<number, number[]>();
  for (let i = aLo; i < aHi; i++) {
    const id = a[i] as number;
    const list = positions.get(id);
    if (list === undefined) {
      positions.set(id, [i]);
    } else {
      list.push(i);
    }
  }
  let best: Run | undefined;
  let bestCount = MAX_CHAIN;
  let bestLength = 0;
  let j = bLo;
  while (j < bHi) {
    const list = positions.get(b[j] as number);
    if (list === undefined || list.length > bestCount) {
      j++;
      continue;
    }
    let next = j + 1;
    for (const i of list) {
      let aStart = i;
      let bStart = j;
      while (aStart > aLo && bStart > bLo && a[aStart - 1] === b[bStart - 1]) {
        aStart--;
        bStart--;
      }
      let aEnd = i + 1;
      let bEnd = j + 1;
      while (aEnd < aHi && bEnd < bHi && a[aEnd] === b[bEnd]) {
        aEnd++;
        bEnd++;
      }
      let count = list.length;
      for (let k = aStart; k < aEnd; k++) {
        count = Math.min(count, (positions.get(a[k] as number) as number[]).length);
      }
      if (count < bestCount || (count === bestCount && aEnd - aStart > bestLength)) {
        best = { aStart, aEnd, bStart, bEnd };
        bestCount = count;
        bestLength = aEnd - aStart;
      }
      next = Math.max(next, bEnd);
    }
    j = next;
  }
  return best;
}

/** Greedy Myers diff over one region. Appends matches to `out`, or nothing when the budget is exceeded. */
function myers(a: ArrayLike<number>, b: ArrayLike<number>, aLo: number, aHi: number, bLo: number, bHi: number, limit: number, out: [number, number][]): void {
  const n = aHi - aLo;
  const m = bHi - bLo;
  const maxD = Math.min(n + m, limit);
  const trace: Int32Array[] = [];
  let previous = new Int32Array(0);
  for (let d = 0; d <= maxD; d++) {
    const current = new Int32Array(2 * d + 1);
    for (let k = -d; k <= d; k += 2) {
      let x: number;
      if (d === 0) {
        x = 0;
      } else if (k === -d || (k !== d && (previous[k - 1 + d - 1] as number) < (previous[k + 1 + d - 1] as number))) {
        x = previous[k + 1 + d - 1] as number;
      } else {
        x = (previous[k - 1 + d - 1] as number) + 1;
      }
      let y = x - k;
      while (x < n && y < m && a[aLo + x] === b[bLo + y]) {
        x++;
        y++;
      }
      current[k + d] = x;
      if (x >= n && y >= m) {
        trace.push(current);
        backtrack(trace, n, m, aLo, bLo, out);
        return;
      }
    }
    trace.push(current);
    previous = current;
  }
}

function backtrack(trace: readonly Int32Array[], n: number, m: number, aLo: number, bLo: number, out: [number, number][]): void {
  let x = n;
  let y = m;
  for (let d = trace.length - 1; d > 0; d--) {
    const previous = trace[d - 1] as Int32Array;
    const k = x - y;
    const down = k === -d || (k !== d && (previous[k - 1 + d - 1] as number) < (previous[k + 1 + d - 1] as number));
    const previousK = down ? k + 1 : k - 1;
    const previousX = previous[previousK + d - 1] as number;
    const previousY = previousX - previousK;
    const startX = down ? previousX : previousX + 1;
    while (x > startX) {
      x--;
      y--;
      out.push([aLo + x, bLo + y]);
    }
    x = previousX;
    y = previousY;
  }
  while (x > 0 && y > 0) {
    x--;
    y--;
    out.push([aLo + x, bLo + y]);
  }
}

/** Interns strings as dense integer ids so sequences can be compared as numbers. */
export class Interner {
  private readonly ids = new Map<string, number>();

  id(value: string): number {
    let id = this.ids.get(value);
    if (id === undefined) {
      id = this.ids.size;
      this.ids.set(value, id);
    }
    return id;
  }
}
