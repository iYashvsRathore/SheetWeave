import * as path from 'node:path';
import { parseArgs } from 'node:util';
import { writeFixtures } from '../test/fixtures/generator/index';

const DEFAULT_OUT = path.join('test', 'fixtures', 'generated');

async function main(): Promise<void> {
  const { values } = parseArgs({
    options: {
      out: { type: 'string', default: DEFAULT_OUT },
      'skip-large': { type: 'boolean', default: false },
      help: { type: 'boolean', default: false },
    },
  });
  if (values.help) {
    console.log('Usage: npm run fixtures -- [--out <dir>] [--skip-large]');
    console.log(`Writes scenario workbooks, invalid inputs and manifest.json to ${DEFAULT_OUT} by default.`);
    return;
  }
  const outDir = path.resolve(values.out);
  const started = Date.now();
  const manifest = await writeFixtures(outDir, { skipLarge: values['skip-large'] });
  for (const scenario of manifest.scenarios) {
    console.log(`  ${scenario.id.padEnd(20)} ${Object.keys(scenario.files).join(', ')}`);
  }
  console.log(`  invalid inputs       ${manifest.invalid.length}`);
  console.log(`Fixtures written to ${outDir} in ${((Date.now() - started) / 1000).toFixed(1)} s.`);
}

main().catch((error: unknown) => {
  console.error(error instanceof Error ? error.message : error);
  process.exitCode = 1;
});
