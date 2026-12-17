import { cellReference, type CellValue } from '../engine';
import { REL } from './package';
import { readWorkbook } from './reader';
import type { ExpectedSheet } from './writer';
import { decodeXml, parseXml } from './xml';

/**
 * Reopens a written workbook with the production reader and checks that it is a consistent package
 * whose sheets hold exactly the expected cells. Problems are structural descriptions (part names,
 * sheet names, cell references) and never contain cell values.
 */
export function validateWorkbook(bytes: Uint8Array, expected: readonly ExpectedSheet[]): string[] {
  const problems: string[] = [];
  let workbook;
  try {
    workbook = readWorkbook(bytes);
  } catch (error: unknown) {
    return [`The written file cannot be read back (${error instanceof Error ? error.name : 'unknown error'}).`];
  }
  const pkg = workbook.pkg;
  const parts = pkg.parts();
  if (parts[0] !== '[Content_Types].xml') {
    problems.push('[Content_Types].xml is not the first part');
  }
  for (const part of parts) {
    if (part === '[Content_Types].xml' || part.endsWith('/')) {
      continue;
    }
    if (pkg.contentType(part) === undefined) {
      problems.push(`${part} has no content type`);
    }
    const lower = part.toLowerCase();
    if (lower.endsWith('.xml') || lower.endsWith('.rels')) {
      try {
        parseXml(decodeXml(pkg.read(part), part), part);
      } catch {
        problems.push(`${part} is not well-formed XML`);
      }
    }
  }
  for (const [part] of pkg.overrides) {
    if (!pkg.has(part)) {
      problems.push(`content type declared for missing part ${part}`);
    }
  }
  for (const source of ['', ...parts.filter((p) => !p.endsWith('.rels'))]) {
    for (const rel of pkg.rels(source)) {
      if (!rel.external && !pkg.has(rel.target)) {
        problems.push(`${source || 'package'} refers to missing part ${rel.target}`);
      }
    }
  }
  if (workbook.workbookRels.some((r) => r.type === REL.calcChain)) {
    problems.push('calcChain.xml is still referenced');
  }

  const names = workbook.sheets.map((s) => s.name);
  const expectedNames = expected.map((s) => s.name);
  if (names.join('\u0001') !== expectedNames.join('\u0001')) {
    problems.push('the sheets are not the expected ones');
  }
  for (const sheet of expected) {
    const read = workbook.sheets.find((s) => s.name === sheet.name);
    if (read === undefined) {
      continue;
    }
    let count = 0;
    for (const row of read.cells) {
      for (const cell of row) {
        if (cell === null) {
          continue;
        }
        count++;
        const ref = cellReference(cell);
        const want = sheet.cells.get(ref);
        if (want === undefined) {
          problems.push(`${sheet.name}!${ref} is unexpected`);
        } else if (!sameValue(cell.value, want.value) || (cell.formula ?? '') !== (want.formula ?? '') || workbook.styles.fingerprint(cell.s) !== want.style) {
          problems.push(`${sheet.name}!${ref} differs from the merge result`);
        }
        if (problems.length > 50) {
          return problems;
        }
      }
    }
    if (count !== sheet.cells.size) {
      problems.push(`${sheet.name} has ${count} cells instead of ${sheet.cells.size}`);
    }
  }
  return problems;
}

function sameValue(a: CellValue, b: CellValue): boolean {
  if (a.type !== b.type) {
    return false;
  }
  return a.type === 'blank' || (a as { value: unknown }).value === (b as { value: unknown }).value;
}
