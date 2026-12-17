import js from '@eslint/js';
import globals from 'globals';
import tseslint from 'typescript-eslint';

const bannedChildProcess = {
  name: 'child_process',
  importNames: ['exec', 'execSync'],
  message: 'Call git with execFile and an argument array. Never build a shell string.',
};

const shellExecutionRules = {
  'no-restricted-imports': [
    'error',
    { paths: [bannedChildProcess, { ...bannedChildProcess, name: 'node:child_process' }] },
  ],
  'no-restricted-syntax': [
    'error',
    {
      selector: "Property[key.name='shell'][value.value=true]",
      message: 'Spawning through a shell is not allowed. Pass an argument array instead.',
    },
  ],
};

/** Modules a pure layer must never import. */
const platformModules = [
  'vscode',
  'fs',
  'node:fs',
  'fs/promises',
  'node:fs/promises',
  'child_process',
  'node:child_process',
  'worker_threads',
  'node:worker_threads',
];

export default tseslint.config(
  {
    ignores: [
      'node_modules/**',
      'dist/**',
      'out/**',
      'coverage/**',
      '.vscode-test/**',
      'samples/**',
      'test/fixtures/generated/**',
      'docs/**',
      '*.vsix',
    ],
  },
  js.configs.recommended,
  ...tseslint.configs.strictTypeChecked,
  {
    languageOptions: {
      parserOptions: {
        projectService: true,
        tsconfigRootDir: import.meta.dirname,
      },
      globals: { ...globals.node },
    },
    rules: {
      ...shellExecutionRules,
      '@typescript-eslint/no-explicit-any': 'error',
      '@typescript-eslint/explicit-module-boundary-types': 'error',
      '@typescript-eslint/restrict-template-expressions': ['error', { allowNumber: true }],
      'no-console': ['error', { allow: ['warn', 'error'] }],
    },
  },
  {
    files: ['src/engine/**/*.ts'],
    rules: {
      'no-restricted-imports': [
        'error',
        {
          paths: platformModules.map((name) => ({
            name,
            message: 'src/engine is pure: no VS Code, file system, process or thread access.',
          })),
          patterns: [
            {
              group: ['**/host/**', '**/git/**', '**/ooxml/**', '**/webview/**'],
              message: 'src/engine must not depend on other layers.',
            },
          ],
        },
      ],
    },
  },
  {
    files: ['src/ooxml/**/*.ts', 'src/shared/**/*.ts', 'src/git/**/*.ts'],
    rules: {
      'no-restricted-imports': [
        'error',
        {
          paths: [
            { name: 'vscode', message: 'This layer must not depend on VS Code.' },
            bannedChildProcess,
            { ...bannedChildProcess, name: 'node:child_process' },
          ],
          patterns: [
            { group: ['**/host/**', '**/webview/**'], message: 'Lower layers must not depend on host or webview.' },
          ],
        },
      ],
    },
  },
  {
    files: ['scripts/**/*.ts'],
    rules: {
      // Developer scripts report progress on the console.
      'no-console': 'off',
    },
  },
  {
    files: ['**/*.mjs'],
    ...tseslint.configs.disableTypeChecked,
  },
);
