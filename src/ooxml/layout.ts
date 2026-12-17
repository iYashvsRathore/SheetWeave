import { MAX_COLUMNS, MAX_ROWS, type SheetDiff, type SheetResult, type Side, type Version } from '../engine';

/**
 * Where each row and column of one version ends up in a target layout (the merge result, or the base
 * when comparing a side's settings with the base).
 *
 * Range semantics follow Excel: a range keeps every surviving row between its first and last row,
 * plus rows inserted inside it. Rows inserted just below its last row are outside it. A range whose
 * end row was removed shrinks to the last surviving row. Positions past the version's used area
 * shift by the difference in length, as rows below an insertion do in Excel.
 */
export class AxisMap {
  private next?: Int32Array;
  private previous?: Int32Array;

  constructor(
    /** Source index → target index, or -1 when the source row or column is not in the target. */
    readonly map: Int32Array,
    readonly targetLength: number,
    readonly max: number,
  ) {}

  get sourceLength(): number {
    return this.map.length;
  }

  get identity(): boolean {
    if (this.map.length !== this.targetLength) {
      return false;
    }
    for (let i = 0; i < this.map.length; i++) {
      if (this.map[i] !== i) {
        return false;
      }
    }
    return true;
  }

  /** True when the mapped indexes keep their order. Ranges can only be mapped safely then. */
  get monotone(): boolean {
    let last = -1;
    for (const target of this.map) {
      if (target >= 0) {
        if (target <= last) {
          return false;
        }
        last = target;
      }
    }
    return true;
  }

  private get delta(): number {
    return this.targetLength - this.map.length;
  }

  /** Target index of one row or column, or `undefined` when it was removed or falls off the sheet. */
  index(i: number): number | undefined {
    if (i >= this.map.length) {
      const shifted = i + this.delta;
      return shifted >= 0 && shifted < this.max ? shifted : undefined;
    }
    const target = this.map[i] as number;
    return target < 0 ? undefined : target;
  }

  private survivors(): { next: Int32Array; previous: Int32Array } {
    if (this.next === undefined || this.previous === undefined) {
      const n = this.map.length;
      const next = new Int32Array(n + 1).fill(-1);
      const previous = new Int32Array(n).fill(-1);
      for (let i = n - 1; i >= 0; i--) {
        next[i] = (this.map[i] as number) >= 0 ? i : (next[i + 1] as number);
      }
      let last = -1;
      for (let i = 0; i < n; i++) {
        if ((this.map[i] as number) >= 0) {
          last = i;
        }
        previous[i] = last;
      }
      this.next = next;
      this.previous = previous;
    }
    return { next: this.next, previous: this.previous };
  }

  /** Target span of the source span `[start, end]` (inclusive), or `undefined` when nothing of it survives. */
  span(start: number, end: number): [number, number] | undefined {
    const lo = Math.min(start, end);
    const hi = Math.max(start, end);
    const n = this.map.length;
    const clampEnd = (value: number): number => (hi >= this.max - 1 ? this.max - 1 : Math.min(value, this.max - 1));
    if (lo >= n) {
      const a = lo + this.delta;
      const b = clampEnd(hi + this.delta);
      return a >= 0 && a < this.max && b >= a ? [a, b] : undefined;
    }
    const { next, previous } = this.survivors();
    const first = next[lo] as number;
    let a: number | undefined;
    if (first >= 0 && first <= hi) {
      a = this.map[first];
    } else if (hi >= n) {
      a = this.targetLength;
    }
    let b: number | undefined;
    if (hi >= n) {
      b = clampEnd(hi + this.delta);
    } else {
      const last = previous[hi] as number;
      b = last >= lo ? (this.map[last]) : undefined;
    }
    if (a === undefined || b === undefined || b < a || a >= this.max) {
      return undefined;
    }
    return [a, b];
  }

  static identity(length: number, max: number): AxisMap {
    return new AxisMap(Int32Array.from({ length }, (_, i) => i), length, max);
  }

  /** Every source index removed: the sheet is not in the target. */
  static removed(length: number, max: number): AxisMap {
    return new AxisMap(new Int32Array(length).fill(-1), 0, max);
  }
}

export interface SheetLayout {
  readonly rows: AxisMap;
  readonly cols: AxisMap;
}

/** How `version`'s rows and columns of `sheet` map into the merge result `result`. */
export function resultLayout(sheet: SheetDiff, result: SheetResult | undefined, version: Version, sourceRowCount: number, sourceColCount: number): SheetLayout {
  if (result === undefined) {
    return { rows: AxisMap.removed(sourceRowCount, MAX_ROWS), cols: AxisMap.removed(sourceColCount, MAX_COLUMNS) };
  }
  const exact = new Int32Array(sourceRowCount).fill(-1);
  const linked = new Int32Array(sourceRowCount).fill(-1);
  result.rows.forEach((row, r) => {
    if (row.kind !== 'row') {
      return;
    }
    const index = row[version];
    if (index === undefined || index >= sourceRowCount) {
      return;
    }
    const isExact = row.from === version || row.source === 'unchanged' || (version === 'base' && row.source === 'base');
    const target = isExact ? exact : linked;
    if ((target[index] as number) < 0) {
      target[index] = r;
    }
  });
  const rows = new Int32Array(sourceRowCount);
  for (let i = 0; i < sourceRowCount; i++) {
    rows[i] = (exact[i] as number) >= 0 ? (exact[i] as number) : (linked[i] as number);
  }
  const cols = new Int32Array(sourceColCount).fill(-1);
  result.columns.forEach((column, c) => {
    const index = column[version];
    if (index !== undefined && index < sourceColCount) {
      cols[index] = c;
    }
  });
  // Columns past the engine's used width (formatting-only columns, pivot output) keep their offset
  // from the last compared column.
  const engineWidth = sheet.columns.filter((c) => c[version] !== undefined).length;
  const shift = result.columns.length - engineWidth;
  for (let i = engineWidth; i < sourceColCount; i++) {
    const shifted = i + shift;
    cols[i] = shifted >= 0 && shifted < MAX_COLUMNS ? shifted : -1;
  }
  return {
    rows: new AxisMap(rows, result.rows.length, MAX_ROWS),
    cols: new AxisMap(cols, Math.max(0, sourceColCount + shift), MAX_COLUMNS),
  };
}

/**
 * How `side`'s rows and columns map onto `target` (the base, or the other side when there is no
 * base). Used to compare settings such as conditional formats in the same coordinates.
 */
export function comparisonLayout(sheet: SheetDiff, side: Side, target: 'base' | Side): SheetLayout {
  const sourceRows = sheet.rows[side]?.length ?? 0;
  const targetRows = sheet.rows[target]?.length ?? 0;
  const rows = new Int32Array(sourceRows).fill(-1);
  if (target === 'base') {
    const alignment = sheet.alignment[side];
    for (let s = 0; s < sourceRows; s++) {
      rows[s] = alignment?.sideToBase[s] ?? -1;
    }
  } else if (target !== side) {
    for (const segment of sheet.segments) {
      if (segment.kind === 'unchanged') {
        for (let k = 0; k < segment[side].end - segment[side].start; k++) {
          rows[segment[side].start + k] = segment[target].start + k;
        }
      }
    }
    for (const hunk of sheet.hunks) {
      for (const [c, i] of hunk.sameOnBoth) {
        rows[side === 'current' ? c : i] = side === 'current' ? i : c;
      }
    }
  } else {
    for (let s = 0; s < sourceRows; s++) {
      rows[s] = s;
    }
  }
  const sourceCols = sheet.columns.filter((c) => c[side] !== undefined).length;
  const targetCols = sheet.columns.filter((c) => c[target] !== undefined).length;
  const cols = new Int32Array(sourceCols).fill(-1);
  for (const column of sheet.columns) {
    const from = column[side];
    const to = column[target];
    if (from !== undefined && to !== undefined) {
      cols[from] = to;
    }
  }
  return { rows: new AxisMap(rows, targetRows, MAX_ROWS), cols: new AxisMap(cols, targetCols, MAX_COLUMNS) };
}
