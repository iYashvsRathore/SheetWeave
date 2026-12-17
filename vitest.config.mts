import { defineConfig } from 'vitest/config';

export default defineConfig({
  test: {
    include: ['test/unit/**/*.test.ts', 'test/webview/**/*.test.{ts,tsx}'],
    environment: 'node',
    testTimeout: 60_000,
    // The git tests start many git processes and the webview tests load jsdom; too many workers at once made a worker miss its start-up deadline.
    maxWorkers: 4,
    coverage: {
      provider: 'v8',
      include: ['src/**/*.{ts,tsx}', 'test/fixtures/generator/**/*.ts'],
      // These are covered by the integration tests in a real VS Code: the extension entry point, the
      // custom editor, git API, command and maintenance glue, the worker thread entry, and the webview bootstrap.
      exclude: ['src/extension.ts', 'src/host/mergeEditor.ts', 'src/host/gitApi.ts', 'src/host/resolveCommand.ts', 'src/host/maintenance.ts', 'src/host/worker.ts', 'src/webview/index.tsx'],
      reporter: ['text-summary', 'html'],
      reportsDirectory: 'coverage',
      thresholds: {
        'src/engine/**': { branches: 90 },
        'src/ooxml/**': { branches: 90 },
      },
    },
  },
});
