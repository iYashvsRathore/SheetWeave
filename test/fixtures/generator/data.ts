/** Deterministic data for fixtures. Every run produces the same values. */

export function seededRandom(seed: number): () => number {
  // mulberry32
  let state = seed >>> 0;
  return () => {
    state = (state + 0x6d2b79f5) >>> 0;
    let t = state;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

export function pick<T>(random: () => number, items: readonly T[]): T {
  return items[Math.floor(random() * items.length)] as T;
}

/** Multiples of 10 between 100 and 9,900. */
export function amount(random: () => number): number {
  return 100 + Math.floor(random() * 981) * 10;
}

export const CUSTOMERS = [
  'Asha Traders',
  'Nova Retail',
  'Kite Foods',
  'Blue Peak',
  'Zen Labs',
  'Orbit Co',
  'Lumen Supply',
  'Cedar & Pine',
  'Harbor Tools',
  'Atlas Freight',
  'Quartz Media',
  'Maple Dairy',
  'Summit Gear',
  'Delta Textiles',
  'Pixel Forge',
  'Willow Pharma',
  'Echo Logistics',
  'Granite Works',
  'Sunrise Bakery',
  'Vertex Labs',
] as const;

export const REGIONS = ['North', 'South', 'East', 'West'] as const;

export const CITIES = ['Pune', 'Leeds', 'Austin', 'Lyon', 'Osaka', 'Perth', 'Turin', 'Quito'] as const;
