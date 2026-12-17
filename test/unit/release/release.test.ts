import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { strToU8 } from 'fflate';
import { ErrorCodes } from '../../../src/shared/errors';
import { checkEntries } from '../../../scripts/release-check';
import { runtimeClosure } from '../../../scripts/generate-licenses';

const good = (): Record<string, Uint8Array> =>
  Object.fromEntries(
    ['extension/package.json', 'extension/readme.md', 'extension/changelog.md', 'extension/LICENSE.txt', 'extension/THIRD-PARTY-LICENSES.md', 'extension/TROUBLESHOOTING.md', 'extension/dist/extension.js', 'extension/dist/worker.js', 'extension/dist/webview/main.js', 'extension/dist/webview/main.css', 'extension/l10n/bundle.l10n.json', 'extension/images/icon.png'].map((n) => [n, strToU8('ok')]),
  );

describe('release check', () => {
  it('passes a clean package', () => {
    expect(checkEntries(good())).toEqual([]);
  });

  it.each([
    ['source map', 'extension/dist/extension.js.map', 'x'],
    ['TypeScript source', 'extension/src/a.ts', 'x'],
    ['source, test, fixture or dev folder', 'extension/test/fixtures/a.json', 'x'],
    ['workbook', 'extension/a.xlsx', 'x'],
    ['secret-like file', 'extension/.env', 'x'],
    ['dev file', 'extension/package-lock.json', 'x'],
  ])('rejects a %s', (rule, name, text) => {
    expect(checkEntries({ ...good(), [name]: strToU8(text) }).map((f) => f.rule)).toContain(rule);
  });

  it.each([
    ['local Windows path', 'const p = "C:\\\\Users\\\\someone\\\\repo"'],
    ['source map reference', '//# sourceMappingURL=a.js.map'],
    ['private key', '-----BEGIN RSA PRIVATE KEY-----'],
    ['token-looking string', 'const t = "ghp_abcdefghijklmnopqrstuvwxyz0123"'],
  ])('rejects a bundle containing a %s', (rule, text) => {
    expect(checkEntries({ ...good(), 'extension/dist/extension.js': strToU8(text) }).map((f) => f.rule)).toContain(rule);
  });

  it('reports a missing required file', () => {
    const entries = good();
    delete entries['extension/changelog.md'];
    expect(checkEntries(entries)).toEqual([{ rule: 'required file', detail: 'extension/changelog.md is missing' }]);
  });
});

describe('troubleshooting guide', () => {
  it('documents every error code, and only codes that exist', () => {
    const defined = new Set(Object.values(ErrorCodes));
    const documented = new Set(readFileSync('TROUBLESHOOTING.md', 'utf8').match(/EMR\d{4}/g));
    expect([...defined].filter((c) => !documented.has(c))).toEqual([]);
    expect([...documented].filter((c) => !(defined as Set<string>).has(c))).toEqual([]);
  });
});

describe('third-party licences', () => {
  it('lists every bundled runtime package, and THIRD-PARTY-LICENSES.md is current', async () => {
    const own = JSON.parse(readFileSync('package.json', 'utf8')) as { dependencies: Record<string, string> };
    const names = (await runtimeClosure(Object.keys(own.dependencies))).map((m) => m.name);
    expect(names).toEqual(['fflate', 'react', 'react-dom', 'scheduler']);
    const doc = readFileSync('THIRD-PARTY-LICENSES.md', 'utf8');
    for (const name of names) {
      expect(doc).toContain(`### ${name} `);
    }
  });
});
