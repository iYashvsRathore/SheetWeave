/**
 * Minimal writer for Compound File Binary format version 3 ([MS-CFB]), 512-byte sectors.
 * Streams smaller than 4096 bytes are stored in the mini stream as the spec requires.
 * Supports up to 109 FAT sectors (about 6.8 MB), which is ample for fixtures.
 */

export interface CfbStream {
  readonly kind: 'stream';
  readonly name: string;
  readonly data: Uint8Array;
}

export interface CfbStorage {
  readonly kind: 'storage';
  readonly name: string;
  readonly children: readonly CfbEntry[];
}

export type CfbEntry = CfbStream | CfbStorage;

const SECTOR = 512;
const MINI_SECTOR = 64;
const MINI_CUTOFF = 4096;
const ENTRIES_PER_SECTOR = SECTOR / 128;
const IDS_PER_SECTOR = SECTOR / 4;

export const FREESECT = 0xffffffff;
export const ENDOFCHAIN = 0xfffffffe;
export const FATSECT = 0xfffffffd;
export const NOSTREAM = 0xffffffff;

export const CFB_SIGNATURE = Uint8Array.of(0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1);

interface DirNode {
  readonly name: string;
  readonly type: 1 | 2 | 5;
  readonly data?: Uint8Array;
  left: number;
  right: number;
  child: number;
  start: number;
  size: number;
}

/** CFB sibling order: shorter names first, then case-insensitive code unit comparison. */
export function compareCfbNames(a: string, b: string): number {
  if (a.length !== b.length) {
    return a.length - b.length;
  }
  const ua = a.toUpperCase();
  const ub = b.toUpperCase();
  return ua < ub ? -1 : ua > ub ? 1 : 0;
}

export function writeCfb(rootChildren: readonly CfbEntry[]): Uint8Array {
  const nodes: DirNode[] = [{ name: 'Root Entry', type: 5, left: NOSTREAM, right: NOSTREAM, child: NOSTREAM, start: ENDOFCHAIN, size: 0 }];

  const addChildren = (parentIndex: number, children: readonly CfbEntry[]): void => {
    const sorted = [...children].sort((x, y) => compareCfbNames(x.name, y.name));
    for (let i = 1; i < sorted.length; i++) {
      if (compareCfbNames((sorted[i - 1] as CfbEntry).name, (sorted[i] as CfbEntry).name) === 0) {
        throw new Error(`Duplicate CFB entry name ${(sorted[i] as CfbEntry).name}`);
      }
    }
    const indices = sorted.map((entry) => {
      if (entry.name.length === 0 || entry.name.length > 31 || /[/\\:!]/.test(entry.name)) {
        throw new Error(`Invalid CFB entry name "${entry.name}"`);
      }
      const index = nodes.length;
      nodes.push({
        name: entry.name,
        type: entry.kind === 'storage' ? 1 : 2,
        ...(entry.kind === 'stream' ? { data: entry.data } : {}),
        left: NOSTREAM,
        right: NOSTREAM,
        child: NOSTREAM,
        start: entry.kind === 'stream' ? ENDOFCHAIN : 0,
        size: entry.kind === 'stream' ? entry.data.length : 0,
      });
      return index;
    });
    // Balanced binary search tree over the sorted siblings; every node is black.
    const build = (lo: number, hi: number): number => {
      if (lo > hi) {
        return NOSTREAM;
      }
      const mid = (lo + hi) >> 1;
      const nodeIndex = indices[mid] as number;
      const node = nodes[nodeIndex] as DirNode;
      node.left = build(lo, mid - 1);
      node.right = build(mid + 1, hi);
      return nodeIndex;
    };
    (nodes[parentIndex] as DirNode).child = build(0, indices.length - 1);
    sorted.forEach((entry, i) => {
      if (entry.kind === 'storage') {
        addChildren(indices[i] as number, entry.children);
      }
    });
  };
  addChildren(0, rootChildren);

  // Mini stream: all streams below the cutoff, each padded to 64-byte mini sectors.
  const miniFat: number[] = [];
  const miniChunks: Uint8Array[] = [];
  for (const node of nodes) {
    if (node.type !== 2 || node.data === undefined || node.size >= MINI_CUTOFF || node.size === 0) {
      continue;
    }
    const count = Math.ceil(node.size / MINI_SECTOR);
    node.start = miniFat.length;
    for (let i = 0; i < count; i++) {
      miniFat.push(i === count - 1 ? ENDOFCHAIN : miniFat.length + 1);
    }
    const padded = new Uint8Array(count * MINI_SECTOR);
    padded.set(node.data);
    miniChunks.push(padded);
  }
  const miniStreamSize = miniFat.length * MINI_SECTOR;
  const largeStreams = nodes.filter((n) => n.type === 2 && n.size >= MINI_CUTOFF);

  const dirSectors = Math.ceil(nodes.length / ENTRIES_PER_SECTOR);
  const miniFatSectors = Math.ceil((miniFat.length * 4) / SECTOR);
  const miniStreamSectors = Math.ceil(miniStreamSize / SECTOR);
  const largeSectors = largeStreams.reduce((sum, n) => sum + Math.ceil(n.size / SECTOR), 0);
  const contentSectors = dirSectors + miniFatSectors + miniStreamSectors + largeSectors;
  let fatSectors = 1;
  while (fatSectors * IDS_PER_SECTOR < fatSectors + contentSectors) {
    fatSectors++;
  }
  if (fatSectors > 109) {
    throw new Error('CFB fixture too large: DIFAT sectors are not supported');
  }

  const totalSectors = fatSectors + contentSectors;
  const fat = new Array<number>(fatSectors * IDS_PER_SECTOR).fill(FREESECT);
  for (let i = 0; i < fatSectors; i++) {
    fat[i] = FATSECT;
  }
  let next = fatSectors;
  const allocate = (count: number): number => {
    if (count === 0) {
      return ENDOFCHAIN;
    }
    const start = next;
    for (let i = 0; i < count; i++) {
      fat[next] = i === count - 1 ? ENDOFCHAIN : next + 1;
      next++;
    }
    return start;
  };
  const dirStart = allocate(dirSectors);
  const miniFatStart = allocate(miniFatSectors);
  const miniStreamStart = allocate(miniStreamSectors);
  for (const node of largeStreams) {
    node.start = allocate(Math.ceil(node.size / SECTOR));
  }
  const root = nodes[0] as DirNode;
  root.start = miniStreamSize > 0 ? miniStreamStart : ENDOFCHAIN;
  root.size = miniStreamSize;

  const out = new Uint8Array(SECTOR * (1 + totalSectors));
  const view = new DataView(out.buffer);
  const sectorOffset = (sector: number): number => SECTOR * (1 + sector);

  // Header.
  out.set(CFB_SIGNATURE, 0);
  view.setUint16(0x18, 0x003e, true);
  view.setUint16(0x1a, 0x0003, true);
  view.setUint16(0x1c, 0xfffe, true);
  view.setUint16(0x1e, 0x0009, true);
  view.setUint16(0x20, 0x0006, true);
  view.setUint32(0x28, 0, true);
  view.setUint32(0x2c, fatSectors, true);
  view.setUint32(0x30, dirStart, true);
  view.setUint32(0x34, 0, true);
  view.setUint32(0x38, MINI_CUTOFF, true);
  view.setUint32(0x3c, miniFatSectors > 0 ? miniFatStart : ENDOFCHAIN, true);
  view.setUint32(0x40, miniFatSectors, true);
  view.setUint32(0x44, ENDOFCHAIN, true);
  view.setUint32(0x48, 0, true);
  for (let i = 0; i < 109; i++) {
    view.setUint32(0x4c + i * 4, i < fatSectors ? i : FREESECT, true);
  }

  fat.forEach((value, i) => {
    view.setUint32(sectorOffset(0) + i * 4, value, true);
  });

  nodes.forEach((node, i) => {
    const base = sectorOffset(dirStart) + i * 128;
    for (let c = 0; c < node.name.length; c++) {
      view.setUint16(base + c * 2, node.name.charCodeAt(c), true);
    }
    view.setUint16(base + 64, (node.name.length + 1) * 2, true);
    out[base + 66] = node.type;
    out[base + 67] = 1;
    view.setUint32(base + 68, node.left, true);
    view.setUint32(base + 72, node.right, true);
    view.setUint32(base + 76, node.child, true);
    view.setUint32(base + 116, node.size === 0 && node.type === 2 ? ENDOFCHAIN : node.start, true);
    view.setUint32(base + 120, node.size, true);
  });
  // Unused directory slots must be empty entries with NOSTREAM links.
  for (let i = nodes.length; i < dirSectors * ENTRIES_PER_SECTOR; i++) {
    const base = sectorOffset(dirStart) + i * 128;
    view.setUint32(base + 68, NOSTREAM, true);
    view.setUint32(base + 72, NOSTREAM, true);
    view.setUint32(base + 76, NOSTREAM, true);
  }

  if (miniFatSectors > 0) {
    const base = sectorOffset(miniFatStart);
    for (let i = 0; i < miniFatSectors * IDS_PER_SECTOR; i++) {
      view.setUint32(base + i * 4, i < miniFat.length ? (miniFat[i] as number) : FREESECT, true);
    }
  }
  let miniOffset = sectorOffset(miniStreamStart);
  for (const chunk of miniChunks) {
    out.set(chunk, miniOffset);
    miniOffset += chunk.length;
  }
  for (const node of largeStreams) {
    out.set(node.data as Uint8Array, sectorOffset(node.start));
  }
  return out;
}
