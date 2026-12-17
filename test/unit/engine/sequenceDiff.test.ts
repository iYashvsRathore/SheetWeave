import { describe, expect, it } from 'vitest';
import { diffSequences, Interner } from '../../../src/engine/sequenceDiff';
import { seededRandom } from '../../fixtures/generator/data';

function lcsLength(a: readonly number[], b: readonly number[]): number {
  let previous = new Array<number>(b.length + 1).fill(0);
  for (const x of a) {
    const row = [0];
    b.forEach((y, j) => row.push(x === y ? (previous[j] as number) + 1 : Math.max(previous[j + 1] as number, row[j] as number)));
    previous = row;
  }
  return previous[b.length] as number;
}

function expectValid(a: readonly number[], b: readonly number[], m: { a: readonly number[]; b: readonly number[] }): void {
  expect(m.a.length).toBe(m.b.length);
  m.a.forEach((ai, k) => {
    const bi = m.b[k] as number;
    expect(a[ai]).toBe(b[bi]);
    if (k > 0) {
      expect(ai).toBeGreaterThan(m.a[k - 1] as number);
      expect(bi).toBeGreaterThan(m.b[k - 1] as number);
    }
  });
}

const randomArray = (random: () => number, length: number, alphabet: number): number[] => Array.from({ length }, () => Math.floor(random() * alphabet));

describe('diffSequences', () => {
  it('handles empty and identical inputs', () => {
    expect(diffSequences([], [])).toEqual({ a: [], b: [] });
    expect(diffSequences([1, 2], [])).toEqual({ a: [], b: [] });
    expect(diffSequences([1, 2, 3], [1, 2, 3])).toEqual({ a: [0, 1, 2], b: [0, 1, 2] });
  });

  it('aligns an insertion and a replacement', () => {
    expect(diffSequences([1, 2, 3, 4], [1, 9, 2, 3, 8])).toEqual({ a: [0, 1, 2], b: [0, 2, 3] });
  });

  it('keeps duplicates as separate elements', () => {
    expect(diffSequences([5, 5, 7, 5], [5, 7, 5, 5])).toEqual({ a: [0, 2, 3], b: [0, 1, 3] });
  });

  it('returns valid alignments on random inputs', () => {
    const random = seededRandom(99);
    for (let trial = 0; trial < 200; trial++) {
      const a = randomArray(random, Math.floor(random() * 40), 1 + Math.floor(random() * 12));
      const b = randomArray(random, Math.floor(random() * 40), 1 + Math.floor(random() * 12));
      const m = diffSequences(a, b);
      expectValid(a, b, m);
      // Histogram diff is not always minimal, but it never misses everything that is common.
      expect(m.a.length > 0 || lcsLength(a, b) === 0).toBe(true);
    }
  });

  it('falls back to an optimal Myers diff when no element is rare', () => {
    const random = seededRandom(7);
    for (let trial = 0; trial < 5; trial++) {
      const a = randomArray(random, 300, 2);
      const b = randomArray(random, 300, 2);
      const m = diffSequences(a, b);
      expectValid(a, b, m);
      expect(m.a.length).toBe(lcsLength(a, b));
    }
  });

  it('reports a replaced region when the edit budget runs out', () => {
    // 100 zeros and 100 ones in alternation: no element is rare enough to anchor on.
    const a = [0, ...Array.from({ length: 200 }, (_, i) => i % 2), 9];
    const b = [0, ...Array.from({ length: 200 }, (_, i) => (i + 1) % 2), 9];
    const m = diffSequences(a, b, 1);
    expect(m).toEqual({ a: [0, 201], b: [0, 201] });
    expect(diffSequences(a, b).a).toHaveLength(201);
  });

  it('aligns 100,000 rows with scattered edits quickly', () => {
    const a = Array.from({ length: 100_000 }, (_, i) => i);
    const b = a.map((x) => (x % 997 === 0 ? -x - 1 : x));
    const started = performance.now();
    const m = diffSequences(a, b);
    expect(m.a.length).toBe(100_000 - Math.ceil(100_000 / 997));
    // Well under a second on an idle machine; the budget leaves room for loaded CI runners.
    expect(performance.now() - started).toBeLessThan(15_000);
  });
});

describe('Interner', () => {
  it('gives equal strings equal dense ids', () => {
    const interner = new Interner();
    expect([interner.id('a'), interner.id('b'), interner.id('a')]).toEqual([0, 1, 0]);
  });
});
