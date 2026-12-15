import js from '@eslint/js'
import globals from 'globals'
import tseslint from 'typescript-eslint'
import reactHooks from 'eslint-plugin-react-hooks'

export default tseslint.config(
  {
    ignores: [
      '**/node_modules/**',
      '**/dist/**',
      '**/out/**',
      '**/.build/**',
      '**/release/**',
      '**/target/**',
      '**/coverage/**',
      '.task/**', // Isolated test profiles and exported release-candidate checkouts.
      'garbage/**',
      'docs/agent-ppt-implementation/**', // Historical audit snapshots and probe copies.
      'tools/runtime/release-lock/**', // Generated compiler mirror.
      'tools/image2ppt-runtime/python/**', // Bundled third-party interpreter.
      '打包版本/**',
      '参考代码/**',
      '思路/**',
      '测试/**', // Local archived runs; maintained tests live in apps, packages and e2e.
      '.wrangler/**',
      'scripts/drivers/**',
      'apps/*/build/**',
      'packages/*/src/vendor/**',

      'packages/html2docx/src/browser/**',
    ],
  },
  js.configs.recommended,
  ...tseslint.configs.recommended,
  {
    rules: {

      '@typescript-eslint/no-explicit-any': 'off',
      '@typescript-eslint/no-unused-vars': [
        'error',
        {
          argsIgnorePattern: '^_',
          varsIgnorePattern: '^_',
          caughtErrors: 'none',
        },
      ],

      'prefer-const': ['error', { ignoreReadBeforeAssign: true }],
      'no-empty': ['error', { allowEmptyCatch: true }],
    },
  },
  {
    // tsc already checks undefined identifiers with full type info; eslint's

    files: ['**/*.{ts,tsx}'],
    rules: {
      'no-undef': 'off',
    },
  },
  {
    // html2docx's generation layer is ported JS under @ts-nocheck until it is

    files: ['packages/html2docx/src/generate.ts', 'packages/html2docx/src/generate/**/*.ts'],
    rules: {
      '@typescript-eslint/ban-ts-comment': 'off',
    },
  },
  {

    files: ['**/*.tsx'],
    plugins: { 'react-hooks': reactHooks },
    rules: {
      'react-hooks/rules-of-hooks': 'error',
      'react-hooks/exhaustive-deps': 'warn',
    },
  },
  {

    files: ['**/*.{js,mjs,cjs}'],
    languageOptions: {
      globals: { ...globals.node },
    },
    rules: {
      '@typescript-eslint/no-require-imports': 'off',
    },
  },
  {
    files: ['e2e/**/*.spec.ts'],
    // Playwright parses the first parameter as a destructured fixture list.
    rules: { 'no-empty-pattern': ['error', { allowObjectPatternsAsParameters: true }] },
  },
  {
    files: ['packages/ui/tests/v3/quote-layout-test.mjs', 'tools/probe-standalone-runtime.mjs'],
    languageOptions: { globals: globals.browser },
  },
)
