import cloudflare from '@cloudflare/oxlint-config';
import { defineConfig } from 'oxlint';

// Oxlint runs beside ESLint (`npm run lint:oxlint`, part of `npm run lint`). Its base is the
// Cloudflare preset, which carries most of anti-slop's rules as `quality/*`; the vendored anti-slop
// plugin in tools/oxlint/anti-slop/ adds the ones the preset lacks. docs/LINTING.md records which
// tool owns each check and why some preset rules stay off. Findings that existed when Oxlint was
// adopted are held in oxlint-baseline.json; `scripts/oxlint.mjs` fails on any finding beyond it.

// Rules ESLint (eslint.config.js and ui-components' shared config) already enforces. Each finding
// has one owner, so the preset's copy stays off here.
const ESLINT_OWNED = [
  'constructor-super',
  'for-direction',
  'getter-return',
  'no-array-constructor',
  'no-async-promise-executor',
  'no-case-declarations',
  'no-class-assign',
  'no-compare-neg-zero',
  'no-cond-assign',
  'no-const-assign',
  'no-constant-binary-expression',
  'no-constant-condition',
  'no-control-regex',
  'no-debugger',
  'no-delete-var',
  'no-dupe-class-members',
  'no-dupe-else-if',
  'no-dupe-keys',
  'no-duplicate-case',
  'no-empty',
  'no-empty-character-class',
  'no-empty-pattern',
  'no-empty-static-block',
  'no-ex-assign',
  'no-extra-boolean-cast',
  'no-fallthrough',
  'no-func-assign',
  'no-global-assign',
  'no-import-assign',
  'no-invalid-regexp',
  'no-irregular-whitespace',
  'no-loss-of-precision',
  'no-misleading-character-class',
  'no-new-native-nonconstructor',
  'no-nonoctal-decimal-escape',
  'no-obj-calls',
  'no-prototype-builtins',
  'no-redeclare',
  'no-regex-spaces',
  'no-self-assign',
  'no-setter-return',
  'no-shadow-restricted-names',
  'no-sparse-arrays',
  'no-this-before-super',
  'no-throw-literal',
  'no-undef',
  'no-unexpected-multiline',
  'no-unreachable',
  'no-unsafe-finally',
  'no-unsafe-negation',
  'no-unsafe-optional-chaining',
  'no-unused-expressions',
  'no-unused-labels',
  'no-unused-private-class-members',
  'no-unused-vars',
  'no-useless-assignment',
  'no-useless-backreference',
  'no-useless-catch',
  'no-useless-escape',
  'no-var',
  'no-with',
  'prefer-const',
  'prefer-promise-reject-errors',
  'prefer-rest-params',
  'prefer-spread',
  'preserve-caught-error',
  'require-yield',
  'use-isnan',
  'valid-typeof',
  'typescript/ban-ts-comment',
  'typescript/consistent-type-imports',
  'typescript/no-duplicate-enum-values',
  'typescript/no-empty-object-type',
  'typescript/no-explicit-any',
  'typescript/no-extra-non-null-assertion',
  'typescript/no-floating-promises',
  'typescript/no-import-type-side-effects',
  'typescript/no-misused-new',
  'typescript/no-misused-promises',
  'typescript/no-non-null-asserted-optional-chain',
  'typescript/no-non-null-assertion',
  'typescript/no-require-imports',
  'typescript/no-unnecessary-type-constraint',
  'typescript/no-unsafe-declaration-merging',
  'typescript/no-unsafe-function-type',
  'typescript/no-wrapper-object-types',
  'typescript/only-throw-error',
  'typescript/prefer-as-const',
  'typescript/prefer-namespace-keyword',
  'typescript/switch-exhaustiveness-check',
  'typescript/triple-slash-reference',
  // The React Compiler rules run through eslint-plugin-react-hooks.
  'react/error-boundaries',
  'react/exhaustive-deps',
  'react/globals',
  'react/immutability',
  'react/incompatible-library',
  'react/preserve-manual-memoization',
  'react/purity',
  'react/refs',
  'react/rules-of-hooks',
  'react/set-state-in-effect',
  'react/set-state-in-render',
  'react/static-components',
  'react/unsupported-syntax',
  'react/use-memo',
];

// Preset rules that disagree with this repository's settled style. Style is Prettier's and the
// shared ESLint config's; none of these flags a correctness or evidence problem.
const HOUSE_STYLE = [
  // Prettier formats; braces around single statements are not required here.
  'curly',
  // The code base writes `T[]`; the preset wants `Array<T>`.
  'typescript/array-type',
  // ESLint's consistent-type-imports owns the type-import form.
  'import/consistent-type-specifier-style',
  // Exact-arithmetic tests write digits as authored.
  'unicorn/numeric-separators-style',
];

// Focus checks have one owner per runner: vitest/no-focused-tests for unit tests and
// playwright/no-focused-test for browser tests.
const PRESET_DUPLICATES = ['no-only-tests/no-only-tests'];

const off = (names: string[]) => Object.fromEntries(names.map((name) => [name, 'off' as const]));

const UNIT_TESTS = ['src/**/*.test.ts', 'src/**/*.test.tsx'];
const BROWSER_TESTS = ['e2e/**/*.ts'];

export default defineConfig({
  extends: [cloudflare],
  env: cloudflare.env,
  options: {
    ...cloudflare.options,
    // `eslint-disable` comments belong to ESLint, which reports its unused ones; Oxlint answers to
    // its own `oxlint-disable` comments only.
    respectEslintDisableDirectives: false,
  },
  ignorePatterns: [
    ...cloudflare.ignorePatterns,
    // Generated output, reports and the mutation sandbox.
    'dist/**',
    'labs/build/**',
    'work/**',
    'coverage/**',
    'playwright-report/**',
    'test-results/**',
    'reports/**',
    '.stryker-tmp/**',
    // Type-checked against the built package by `npm run check:package`, as in eslint.config.js.
    // Before a build their package imports do not resolve, so their findings would depend on
    // whether `dist/` exists.
    'examples/**',
    'scripts/fixtures/**',
    // Vendored tooling keeps its upstream form (tools/oxlint/anti-slop/UPSTREAM.md).
    'tools/oxlint/anti-slop/**',
    // Agent tooling directories, never library source.
    '.agent/**',
    '.agents/**',
    '.claude/**',
    '.codex/**',
    '.cursor/**',
  ],
  jsPlugins: [
    { name: 'anti-slop', specifier: './tools/oxlint/anti-slop/index.ts' },
    { name: 'playwright', specifier: 'eslint-plugin-playwright' },
  ],
  rules: {
    ...off(HOUSE_STYLE),
    ...off(PRESET_DUPLICATES),
    // The anti-slop rules the preset does not carry (docs/LINTING.md lists the rest).
    'anti-slop/no-shape-in-symbol-names': 'error',
    'anti-slop/no-unknown-parameters': 'error',
    // Type predicates are where external values are narrowed, so `typeof` stays legal there.
    'anti-slop/no-runtime-typeof': ['error', { allowInTypeGuards: true }],
    'anti-slop/require-safety-comment-for-type-assertion': 'error',
    // A promise's rejection callback takes `cause: unknown`, the one name no-unknown-parameters
    // accepts; catch clauses keep `error`.
    'unicorn/catch-error-name': ['error', { name: 'error', ignore: ['^cause$'] }],
  },
  overrides: [
    {
      files: UNIT_TESTS,
      rules: {
        'anti-slop/no-module-mocking': 'error',
        // Shared helpers that assert: `expect*` wrappers and round-trip checks.
        'vitest/expect-expect': [
          'error',
          { assertFunctionNames: ['expect', 'expect*', 'roundtrip'] },
        ],
        // Vitest's `expect(value, message)` takes a second argument.
        'vitest/valid-expect': ['error', { maxArgs: 2 }],
        'vitest/no-focused-tests': 'error',
        'vitest/no-identical-title': 'error',
      },
    },
    {
      files: BROWSER_TESTS,
      rules: {
        // The preset's Vitest rule matches `*.spec.ts`; browser tests are Playwright's.
        'vitest/require-awaited-expect-poll': 'off',
        'playwright/expect-expect': 'error',
        'playwright/valid-expect': 'error',
        'playwright/no-focused-test': 'error',
        'playwright/missing-playwright-await': 'error',
        'playwright/no-standalone-expect': 'error',
      },
    },
    {
      // Last, so that the preset's per-language overrides cannot turn an ESLint-owned rule back on.
      files: ['**/*'],
      rules: off(ESLINT_OWNED),
    },
    {
      // `instanceof` fails for values from another realm, so it stays banned where data crosses
      // the Excel process, workers, structured clones and host callbacks (model, calculation,
      // Excel, host, document). The grid engine, editor chrome, labs and browser tests ask
      // whether a value is an element, event or error of their own page, which only `instanceof`
      // answers (docs/LINTING.md, decided 2026-12-04).
      files: ['src/engine/**', 'src/editor/**', 'labs/**', 'e2e/**'],
      rules: { '@nkzw/no-instanceof': 'off' },
    },
    {
      // Build and lab scripts report to the terminal.
      files: ['scripts/**'],
      rules: { 'no-console': 'off' },
    },
  ],
});
