// Build entry points with esbuild.
//   node esbuild.mjs                 extension, worker and webview bundles (development, linked source maps)
//   node esbuild.mjs --production    the same, minified, no source maps
//   node esbuild.mjs --scripts       developer scripts (fixtures, sample repository)
//   node esbuild.mjs --integration   extension bundle plus integration test runner and suite
import * as esbuild from 'esbuild';

const args = new Set(process.argv.slice(2));
const production = args.has('--production');

/** @type {import('esbuild').BuildOptions} */
const common = {
  bundle: true,
  platform: 'node',
  format: 'cjs',
  target: 'node22',
  logLevel: 'warning',
  legalComments: 'none',
};

const extension = {
  ...common,
  entryPoints: { extension: 'src/extension.ts', worker: 'src/host/worker.ts' },
  outdir: 'dist',
  external: ['vscode'],
  minify: production,
  // Production builds ship without source maps so local paths never reach the .vsix.
  sourcemap: production ? false : 'linked',
  sourcesContent: false,
};

/** The React merge window. It runs in the webview (a browser context) and bundles React. */
const webview = {
  bundle: true,
  platform: 'browser',
  format: 'iife',
  target: 'es2022',
  logLevel: 'warning',
  legalComments: 'none',
  entryPoints: { main: 'src/webview/index.tsx' },
  outdir: 'dist/webview',
  jsx: 'automatic',
  define: { 'process.env.NODE_ENV': production ? '"production"' : '"development"' },
  minify: production,
  sourcemap: production ? false : 'linked',
  sourcesContent: false,
};

const scripts = {
  ...common,
  entryPoints: {
    'scripts/generate-fixtures': 'scripts/generate-fixtures.ts',
    'scripts/create-sample-repo': 'scripts/create-sample-repo.ts',
    'scripts/write-merged': 'scripts/write-merged.ts',
    'scripts/generate-l10n': 'scripts/generate-l10n.ts',
    'scripts/generate-licenses': 'scripts/generate-licenses.ts',
    'scripts/release-check': 'scripts/release-check.ts',
  },
  outdir: 'out',
  sourcemap: 'inline',
};

const integration = {
  ...common,
  entryPoints: {
    'test/integration/runTest': 'test/integration/runTest.ts',
    'test/integration/suite/index': 'test/integration/suite/index.ts',
    'test/integration/suite/activation.test': 'test/integration/suite/activation.test.ts',
    'test/integration/suite/mergeWindow.test': 'test/integration/suite/mergeWindow.test.ts',
    'test/integration/suite/gitConflict.test': 'test/integration/suite/gitConflict.test.ts',
  },
  outdir: 'out',
  external: ['vscode', 'mocha', '@vscode/test-electron'],
  sourcemap: 'inline',
};

const builds = [];
if (args.has('--scripts')) {
  builds.push(scripts);
} else {
  builds.push(extension, webview);
  if (args.has('--integration')) {
    builds.push(integration);
  }
}

try {
  await Promise.all(builds.map((options) => esbuild.build(options)));
} catch {
  // esbuild has already printed the diagnostics.
  process.exitCode = 1;
}
