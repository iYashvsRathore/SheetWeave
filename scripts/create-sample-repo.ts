import * as path from 'node:path';
import { parseArgs } from 'node:util';
import { createSampleRepo, SAMPLE_REPO_MODES, type SampleRepoMode } from '../test/fixtures/generator/sampleRepo';

function isMode(value: string): value is SampleRepoMode {
  return (SAMPLE_REPO_MODES as readonly string[]).includes(value);
}

async function main(): Promise<void> {
  const { values } = parseArgs({
    options: {
      mode: { type: 'string', default: 'merge' },
      out: { type: 'string' },
      all: { type: 'boolean', default: false },
      help: { type: 'boolean', default: false },
    },
  });
  if (values.help) {
    console.log(`Usage: npm run sample-repo -- [--mode ${SAMPLE_REPO_MODES.join('|')}] [--out <dir>] [--all]`);
    console.log('Creates a git repository under samples/ with every sample workbook left conflicted.');
    return;
  }
  if (!isMode(values.mode)) {
    throw new Error(`Unknown mode "${values.mode}". Use one of: ${SAMPLE_REPO_MODES.join(', ')}.`);
  }
  if (values.all && values.out !== undefined) {
    throw new Error('--out cannot be combined with --all.');
  }
  const modes: readonly SampleRepoMode[] = values.all ? SAMPLE_REPO_MODES : [values.mode];
  for (const mode of modes) {
    const outDir = values.out ?? path.join('samples', mode === 'merge' ? 'conflicted-repo' : `conflicted-repo-${mode}`);
    const result = await createSampleRepo({ outDir, mode });
    console.log(`${mode}: ${result.dir}`);
    console.log(`  ours (stage 2) = ${result.oursLabel}, theirs (stage 3) = ${result.theirsLabel}`);
    for (const conflict of result.conflicts) {
      console.log(`  ${conflict.path.padEnd(24)} stages ${conflict.stages.join(',')}`);
    }
  }
}

main().catch((error: unknown) => {
  console.error(error instanceof Error ? error.message : error);
  process.exitCode = 1;
});
