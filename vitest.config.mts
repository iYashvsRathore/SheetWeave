import { defineConfig } from 'vitest/config';

export default defineConfig({
  test: {
    include: ['test/unit/**/*.test.ts'],
    environment: 'node',
    testTimeout: 60_000,
    coverage: {
      provider: 'v8',
      include: ['src/**/*.ts', 'test/fixtures/generator/**/*.ts'],
      exclude: ['src/extension.ts'],
      reporter: ['text-summary', 'html'],
      reportsDirectory: 'coverage',
      thresholds: {
        'src/engine/**': { branches: 90 },
        'src/ooxml/**': { branches: 90 },
      },
    },
  },
});
