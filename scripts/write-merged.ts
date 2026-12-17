import * as path from 'node:path';
import { mkdir, writeFile } from 'node:fs/promises';
import { ACTIONS, applyToScope, createSession, diffWorkbook, displayText } from '../src/engine';
import { readWorkbook, validateWorkbook, writeMergedWorkbook, type ExpectedSheet } from '../src/ooxml';
import { buildScenarioFiles, prepareGeneratedDirectory, SCENARIOS } from '../test/fixtures/generator/index';

/**
 * Writes the merge result of every fixture scenario for each of the four actions (applied to the whole
 * workbook) to test/fixtures/generated/merged/, with a manifest of what Excel should find in each file.
 * `scripts/verify-merged-excel.ps1` opens them in Excel. Blocked merges are listed with their reasons.
 */

type Expected = string | number | boolean | null;

interface Check {
  readonly kind: 'name' | 'conditionalFormat' | 'validation' | 'note' | 'hyperlink' | 'chartSeries' | 'mergeArea' | 'value';
  readonly sheet?: string;
  readonly cell?: string;
  readonly expected: string | number;
}

function expectedRows(sheet: ExpectedSheet): Expected[][] {
  const rows: Expected[][] = [];
  for (const [ref, cell] of sheet.cells) {
    const m = /^([A-Z]+)(\d+)$/.exec(ref);
    if (m === null) {
      continue;
    }
    let col = 0;
    for (const ch of m[1] as string) {
      col = col * 26 + ch.charCodeAt(0) - 64;
    }
    const row = Number(m[2]) - 1;
    while (rows.length <= row) {
      rows.push([]);
    }
    const target = rows[row] as Expected[];
    while (target.length < col) {
      target.push(null);
    }
    let value: Expected;
    if (cell.formula !== undefined && cell.formula !== 'ARRAY_MEMBER') {
      value = `=${cell.formula}`;
    } else if (cell.value.type === 'number' || cell.value.type === 'boolean') {
      value = cell.value.value;
    } else if (cell.value.type === 'blank') {
      value = null;
    } else {
      value = displayText({ value: cell.value });
    }
    target[col - 1] = value;
  }
  return rows;
}

/** Facts about the layout-shift result that Excel must agree with, derived from the merged rows. */
function layoutShiftChecks(sheet: ExpectedSheet): Check[] {
  const rows = expectedRows(sheet);
  const find = (text: string): number => rows.findIndex((row) => row[0] === text) + 1;
  const total = find('Total');
  const last = total - 1;
  const hours = rows.slice(1, last).reduce((sum, row) => sum + (typeof row[2] === 'number' ? row[2] : 0), 0);
  return [
    { kind: 'name', cell: 'TaskHours', expected: `=Tasks!$C$2:$C$${last}` },
    { kind: 'conditionalFormat', sheet: 'Tasks', expected: `$C$2:$C$${last}` },
    { kind: 'validation', sheet: 'Tasks', expected: `$B$2:$B$${last}` },
    // The note is on the current version of Task 14, the hyperlink on Task 09.
    { kind: 'note', sheet: 'Tasks', expected: `$B$${find('Task 14')}` },
    { kind: 'hyperlink', sheet: 'Tasks', expected: `$A$${find('Task 09')}` },
    { kind: 'chartSeries', sheet: 'Tasks', expected: `=SERIES(Tasks!$C$1,Tasks!$A$2:$A$${last},Tasks!$C$2:$C$${last},1)` },
    { kind: 'mergeArea', sheet: 'Tasks', cell: `A${find('Reviewed by finance')}`, expected: `$A$${find('Reviewed by finance')}:$C$${find('Reviewed by finance')}` },
    { kind: 'value', sheet: 'Tasks', cell: `C${total}`, expected: hours },
  ];
}

/** Pivot table output is refreshed by Excel on load, so its cells are not compared. */
const PIVOT_OUTPUT = '#pivot#';
function maskPivots(rows: Expected[][], areas: readonly { top: number; left: number; bottom: number; right: number }[]): Expected[][] {
  for (const area of areas) {
    for (let r = area.top; r <= area.bottom; r++) {
      for (let c = area.left; c <= area.right; c++) {
        const row = rows[r];
        if (row !== undefined && c < row.length) {
          row[c] = PIVOT_OUTPUT;
        }
      }
    }
  }
  return rows;
}

async function main(): Promise<void> {
  const root = path.resolve('test', 'fixtures', 'generated', 'merged');
  await prepareGeneratedDirectory(root);
  const files: unknown[] = [];
  const blocked: unknown[] = [];
  for (const scenario of SCENARIOS) {
    if (!scenario.inSampleRepo) {
      continue;
    }
    const input = buildScenarioFiles(scenario);
    if (input.current === undefined || input.incoming === undefined) {
      continue;
    }
    const sources = { base: input.base === undefined ? undefined : readWorkbook(input.base), current: readWorkbook(input.current), incoming: readWorkbook(input.incoming) };
    const diff = diffWorkbook(sources.base?.model, sources.current.model, sources.incoming.model);
    for (const action of ACTIONS) {
      const session = applyToScope(createSession(diff, { autoMergeOneSided: false }), 'workbook', action).session;
      const out = writeMergedWorkbook(sources, session);
      if (!out.ok) {
        blocked.push({ scenario: scenario.id, action, blockers: out.blockers });
        console.log(`  ${scenario.id.padEnd(20)} ${action.padEnd(28)} blocked: ${out.blockers.map((b) => b.code).join(', ')}`);
        continue;
      }
      const problems = validateWorkbook(out.bytes, out.expected);
      if (problems.length > 0) {
        throw new Error(`${scenario.id} ${action} failed validation: ${problems.join('; ')}`);
      }
      const written = readWorkbook(out.bytes);
      const relative = path.posix.join(scenario.id, `${action}${path.extname(scenario.fileName)}`);
      await mkdir(path.join(root, scenario.id), { recursive: true });
      await writeFile(path.join(root, relative), out.bytes);
      files.push({
        file: relative,
        scenario: scenario.id,
        action,
        macroEnabled: scenario.fileName.endsWith('.xlsm'),
        sheets: out.expected.map((s) => ({ name: s.name, rows: maskPivots(expectedRows(s), written.sheets.find((w) => w.name === s.name)?.pivotAreas ?? []) })),
        checks: scenario.id === 'layout-shift' ? layoutShiftChecks(out.expected[0] as ExpectedSheet) : [],
      });
      console.log(`  ${scenario.id.padEnd(20)} ${action.padEnd(28)} ${out.summary.sheetsRewritten.length} rewritten, ${out.summary.sheetsAdded.length} added, ${out.summary.sheetsRemoved.length} removed`);
    }
  }
  await writeFile(path.join(root, 'manifest.json'), `${JSON.stringify({ files, blocked }, null, 1)}\n`);
  console.log(`Merged workbooks written to ${root}: ${files.length} files, ${blocked.length} blocked.`);
}

main().catch((error: unknown) => {
  console.error(error instanceof Error ? error.message : String(error));
  process.exitCode = 1;
});
