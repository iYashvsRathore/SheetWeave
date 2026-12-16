// Build entry points with esbuild.
//   node esbuild.mjs                 extension bundle (development, linked source maps)
//   node esbuild.mjs --production    extension bundle (minified, no source maps)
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
  entryPoints: { extension: 'src/extension.ts' },
  outdir: 'dist',
  external: ['vscode'],
  minify: production,
  // Production builds ship without source maps so local paths never reach the .vsix.
  sourcemap: production ? false : 'linked',
  sourcesContent: false,
};

const scripts = {
  ...common,
  entryPoints: {
    'scripts/generate-fixtures': 'scripts/generate-fixtures.ts',
    'scripts/create-sample-repo': 'scripts/create-sample-repo.ts',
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
  },
  outdir: 'out',
  external: ['vscode', 'mocha', '@vscode/test-electron'],
  sourcemap: 'inline',
};

const builds = [];
if (args.has('--scripts')) {
  builds.push(scripts);
} else {
  builds.push(extension);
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
