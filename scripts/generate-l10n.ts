import { writeFile } from 'node:fs/promises';
import * as path from 'node:path';
import { l10nBundle } from '../src/shared/strings';

/** Regenerates l10n/bundle.l10n.json from the string catalog (src/shared/strings.ts). */
async function main(): Promise<void> {
  const file = path.resolve(process.cwd(), 'l10n', 'bundle.l10n.json');
  await writeFile(file, `${JSON.stringify(l10nBundle(), null, 2)}\n`, 'utf8');
  console.log(`Wrote ${file}`);
}

main().catch((error: unknown) => {
  console.error(error);
  process.exitCode = 1;
});
