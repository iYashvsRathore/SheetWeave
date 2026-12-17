import { readFile } from 'node:fs/promises';
import * as path from 'node:path';
import { strFromU8, unzipSync } from 'fflate';

/**
 * Checks a packaged `.vsix` against the release rules: required files present, no source maps,
 * sources, tests, fixtures or dev files, no local paths or secrets-looking strings in the bundles.
 * Usage: node out/scripts/release-check.js [file.vsix]
 */

export interface Finding {
  readonly rule: string;
  readonly detail: string;
}

const REQUIRED = ['extension/package.json', 'extension/readme.md', 'extension/changelog.md', 'extension/LICENSE.txt', 'extension/THIRD-PARTY-LICENSES.md', 'extension/TROUBLESHOOTING.md', 'extension/dist/extension.js', 'extension/dist/worker.js', 'extension/dist/webview/main.js', 'extension/dist/webview/main.css', 'extension/l10n/bundle.l10n.json', 'extension/images/icon.png'];
const FORBIDDEN: readonly [RegExp, string][] = [
  [/\.map$/i, 'source map'],
  [/\.tsx?$/i, 'TypeScript source'],
  [/(^|\/)(src|test|scripts|docs|samples|coverage|out|\.github|\.vscode)\//, 'source, test, fixture or dev folder'],
  [/(^|\/)(\.env|\.npmrc|.*\.(pem|key|pfx))$/i, 'secret-like file'],
  [/\.(xlsx|xlsm|xls|xlsb)$/i, 'workbook'],
  [/(^|\/)(package-lock\.json|tsconfig.*\.json|eslint\.config\..*|vitest\.config\..*|esbuild\.mjs)$/, 'dev file'],
];
const CONTENT: readonly [RegExp, string][] = [
  [/[A-Za-z]:\\{1,2}(Users|Yash)[^"'\n]{0,80}/, 'local Windows path'],
  [/\/(home|Users)\/[a-z][^"'\s]{2,40}\/[^"'\s]{2,}/i, 'local home path'],
  [/-----BEGIN [A-Z ]*PRIVATE KEY-----/, 'private key'],
  [/sourceMappingURL=/, 'source map reference'],
  [/\b(ghp_|github_pat_|AKIA)[A-Za-z0-9_]{16,}/, 'token-looking string'],
];

export function checkEntries(entries: Readonly<Record<string, Uint8Array>>): Finding[] {
  const findings: Finding[] = [];
  const names = Object.keys(entries);
  for (const required of REQUIRED) {
    if (!names.includes(required)) {
      findings.push({ rule: 'required file', detail: `${required} is missing` });
    }
  }
  for (const name of names) {
    for (const [pattern, what] of FORBIDDEN) {
      if (pattern.test(name)) {
        findings.push({ rule: what, detail: name });
      }
    }
    if (/\.(js|css|json|md)$/.test(name)) {
      const text = strFromU8(entries[name] as Uint8Array);
      for (const [pattern, what] of CONTENT) {
        if (name.endsWith('THIRD-PARTY-LICENSES.md') || name.endsWith('readme.md') || name.endsWith('changelog.md')) {
          continue;
        }
        if (pattern.test(text)) {
          findings.push({ rule: what, detail: name });
        }
      }
    }
  }
  return findings;
}

async function main(): Promise<void> {
  const file = process.argv[2] ?? 'sheetweave.vsix';
  const entries = unzipSync(new Uint8Array(await readFile(file)));
  const findings = checkEntries(entries);
  console.log(`${path.basename(file)}: ${Object.keys(entries).length} entries`);
  for (const finding of findings) {
    console.log(`FAIL ${finding.rule}: ${finding.detail}`);
  }
  if (findings.length > 0) {
    process.exitCode = 1;
  } else {
    console.log('PASS: no source maps, sources, tests, fixtures, dev files, local paths or secrets');
  }
}

if (process.argv[1]?.includes('release-check')) {
  main().catch((error: unknown) => {
    console.error(error);
    process.exitCode = 1;
  });
}
