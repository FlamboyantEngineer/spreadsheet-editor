// `npm run test:mutation`: StrykerJS mutates the pilot module below and runs the existing Vitest unit
// tests (vitest.config.ts) against each mutant. Browser tests stay outside the loop. The scope and
// the score floor here are the mutation policy that `.github/workflows/mutation-freshness.yml`
// fingerprints (docs/MUTATION-TESTING.md): changing either requires a fresh run.

/** @type {import('@stryker-mutator/api/core').PartialStrykerOptions} */
export default {
  testRunner: 'vitest',
  vitest: { configFile: 'vitest.config.ts', related: true },
  // Pilot: reference rewriting for copied formulas and structural edits (SE-CALC-2, SE-HOST-MODEL-2).
  mutate: ['src/model/formula-references.ts'],
  coverageAnalysis: 'perTest',
  // The floor: a score below `break` exits non-zero and fails the check. The pilot measured 81.73
  // (2026-12-04, dev 43abfb2); 78 leaves room for small edits to the module without letting its tests
  // weaken. Raise it as tests improve.
  thresholds: { high: 90, low: 80, break: 78 },
  reporters: ['clear-text', 'progress', 'html', 'json'],
  htmlReporter: { fileName: 'reports/mutation/index.html' },
  jsonReporter: { fileName: 'reports/mutation/mutation.json' },
  tempDirName: '.stryker-tmp',
  cleanTempDir: 'always',
  concurrency: 2,
  timeoutMS: 10000,
};
