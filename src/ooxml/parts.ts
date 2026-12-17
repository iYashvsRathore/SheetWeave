import { REL, type Package, type Relationship } from './package';

/** Copying and removing groups of related parts. */

/** `xl/charts/chart3.xml` → `xl/charts/chart{n}.xml`, so a free name can be chosen in the target. */
export function namePattern(part: string): string {
  const slash = part.lastIndexOf('/');
  const dot = part.lastIndexOf('.');
  const stem = dot > slash ? part.slice(0, dot) : part;
  const extension = dot > slash ? part.slice(dot) : '';
  return `${stem.replace(/\d+$/, '')}{n}${extension}`;
}

export interface PartCopier {
  /** Copies `part` and everything it relates to; returns the new part name. */
  copy(part: string): string;
}

/**
 * Copies parts from `source` into `target`, giving each a free name and copying content types and
 * relationships. `transform` may rewrite a part's bytes (for example chart references). Parts are
 * copied once even when several parts refer to them.
 */
export function partCopier(source: Package, target: Package, transform: (part: string, data: Uint8Array, contentType: string | undefined) => Uint8Array): PartCopier {
  const copied = new Map<string, string>();
  const copy = (part: string): string => {
    const done = copied.get(part);
    if (done !== undefined) {
      return done;
    }
    const name = target.freeName(namePattern(part));
    copied.set(part, name);
    const contentType = source.contentType(part);
    const extension = part.slice(part.lastIndexOf('.') + 1).toLowerCase();
    if (source.overrides.has(part)) {
      target.write(name, transform(part, source.read(part), contentType), contentType);
    } else {
      if (contentType !== undefined) {
        target.ensureDefault(extension, contentType);
      }
      target.write(name, transform(part, source.read(part), contentType));
    }
    const rels = source.rels(part).map((rel): Relationship => (rel.external || !source.has(rel.target) ? rel : { ...rel, target: copy(rel.target) }));
    if (rels.length > 0) {
      target.setRels(name, rels);
    }
    return name;
  };
  return { copy };
}

/** Every internal relationship target in the package, counted by how many parts refer to it. */
function inbound(pkg: Package): Map<string, number> {
  const counts = new Map<string, number>();
  for (const part of ['', ...pkg.parts().filter((p) => !p.endsWith('.rels'))]) {
    for (const rel of pkg.rels(part)) {
      if (!rel.external) {
        counts.set(rel.target, (counts.get(rel.target) ?? 0) + 1);
      }
    }
  }
  return counts;
}

/** Removes `part` and every part only it refers to. Returns the removed part names. */
export function removePartTree(pkg: Package, part: string): string[] {
  const removed: string[] = [];
  const counts = inbound(pkg);
  const visit = (name: string): void => {
    if (!pkg.has(name)) {
      return;
    }
    const rels = pkg.rels(name);
    pkg.remove(name);
    pkg.setRels(name, []);
    removed.push(name);
    for (const rel of rels) {
      if (rel.external) {
        continue;
      }
      const remaining = (counts.get(rel.target) ?? 1) - 1;
      counts.set(rel.target, remaining);
      if (remaining <= 0 && rel.type !== REL.pivotCacheDefinition) {
        visit(rel.target);
      }
    }
  };
  visit(part);
  return removed;
}

/**
 * Renumbers the shapes of a VML drawing copied into a workbook that already uses its shape-id
 * block, so note shapes stay unique.
 */
export function renumberVml(vml: string, used: Set<number>): string {
  const idmap = /<o:idmap\b[^>]*\bdata="([\d,]+)"/.exec(vml);
  const blocks = idmap?.[1]?.split(',').map(Number) ?? [];
  if (blocks.every((b) => !used.has(b))) {
    blocks.forEach((b) => used.add(b));
    return vml;
  }
  let next = 1;
  while (used.has(next)) {
    next++;
  }
  used.add(next);
  const oldBase = (blocks[0] ?? 1) * 1024;
  return vml
    .replace(/(<o:idmap\b[^>]*\bdata=")[\d,]+"/, `$1${next}"`)
    .replace(/(\bid="_x0000_s)(\d+)"/g, (_m, lead: string, id: string) => `${lead}${next * 1024 + (Number(id) - oldBase)}"`)
    .replace(/(\bo:spid="_x0000_s)(\d+)"/g, (_m, lead: string, id: string) => `${lead}${next * 1024 + (Number(id) - oldBase)}"`);
}

/** Shape-id blocks used by the VML drawings in a package. */
export function usedVmlBlocks(pkg: Package): Set<number> {
  const used = new Set<number>();
  for (const part of pkg.parts()) {
    if (part.toLowerCase().endsWith('.vml')) {
      const text = new TextDecoder().decode(pkg.read(part));
      const data = /<o:idmap\b[^>]*\bdata="([\d,]+)"/.exec(text)?.[1];
      for (const block of data?.split(',') ?? []) {
        used.add(Number(block));
      }
    }
  }
  return used;
}
