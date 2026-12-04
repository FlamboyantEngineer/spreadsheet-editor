# Linting

`npm run lint` runs ESLint (`npm run lint:eslint`, `eslint.config.js` on the shared ui-components configuration) and then Oxlint (`npm run lint:oxlint`, [`oxlint.config.ts`](../oxlint.config.ts)). Both must pass; [specs/QUALITY.md](../specs/QUALITY.md#se-quality-1---static-anti-slop-checks) states the contract.

## Oxlint

Oxlint 1.96 runs type-aware through `tsrs`, with the [Cloudflare preset](https://github.com/cloudflare/oxlint-config) 0.2.0 as its base. The preset is the one [anti-slop](https://github.com/dmmulroy/anti-slop) recommends, and it already carries most anti-slop rules as `quality/*`. The anti-slop rules it lacks come from the plugin vendored in `tools/oxlint/anti-slop/` ([UPSTREAM.md](../tools/oxlint/anti-slop/UPSTREAM.md) records the commit and license). It needs Node 22.18 or later to load the TypeScript configuration; `.nvmrc` selects Node 22.

Oxlint lints hand-written source, tests, labs and scripts. It skips generated output (`dist/`, `labs/build/`, reports, `.stryker-tmp/`), the vendored plugin, `examples/` and `scripts/fixtures/` (both type-checked against the built package by `npm run check:package`; before a build their imports do not resolve, so their findings would change with `dist/`) and agent tooling directories.

### Who owns each anti-slop rule

| Anti-slop rule                              | Owner                                                                                                      |
| ------------------------------------------- | ---------------------------------------------------------------------------------------------------------- |
| `no-array-filter-map`                       | preset, `quality/no-array-filter-map`                                                                      |
| `no-reduce-accumulator-copy`                | preset, `quality/no-reduce-accumulator-copy`, with `oxc/no-accumulating-spread`                            |
| `no-chained-type-assertions`                | preset, `quality/no-chained-type-assertions`                                                               |
| `no-conditional-empty-object-spread`        | preset, `quality/no-conditional-empty-object-spread`                                                       |
| `no-known-value-widening`                   | preset, `quality/no-known-value-widening`                                                                  |
| `no-object-parameters`                      | preset, `quality/no-object-parameters`                                                                     |
| `no-reflect-apply`, `no-reflect-get`        | preset, `quality/no-reflect-apply`, `quality/no-reflect-get`                                               |
| `no-unknown-returns`                        | preset, `quality/no-unknown-returns`                                                                       |
| `no-unknown-type-aliases`                   | preset, `quality/no-unknown-type-aliases`                                                                  |
| `no-unsafe-dictionary-type`                 | preset, `quality/no-unsafe-dictionary-type`                                                                |
| `no-widen-then-assert`                      | preset, `quality/no-widen-then-assert`                                                                     |
| `no-module-mocking`                         | vendored `anti-slop/no-module-mocking`, unit tests only                                                    |
| `no-runtime-typeof`                         | vendored `anti-slop/no-runtime-typeof`; allowed inside type predicates, where external values are narrowed |
| `no-shape-in-symbol-names`                  | vendored `anti-slop/no-shape-in-symbol-names`                                                              |
| `no-unknown-parameters`                     | vendored `anti-slop/no-unknown-parameters`                                                                 |
| `require-safety-comment-for-type-assertion` | vendored `anti-slop/require-safety-comment-for-type-assertion` (`// SAFETY: <invariant>`)                  |
| `require-readable-spacing`                  | omitted: Prettier owns layout, and adopting it would mean a 5,800-finding autofix across the code base     |
| Effect rules                                | omitted: the repository does not use Effect                                                                |

Test checks: `vitest/expect-expect` (helpers named `expect*` and `roundtrip` count as assertions), `vitest/valid-expect` (Vitest's optional message argument allowed), `vitest/no-focused-tests` and `vitest/no-identical-title` apply to `src/**/*.test.ts(x)`; `playwright/expect-expect`, `valid-expect`, `no-focused-test`, `missing-playwright-await` and `no-standalone-expect` (from `eslint-plugin-playwright`) apply to `e2e/`. The preset's `no-only-tests` and its Vitest rule on `*.spec.*` files are off, so each finding has one owner.

### Adjusted preset rules

- `unicorn/catch-error-name` also accepts `cause`. A promise's rejection callback takes `(cause: unknown)`, because `typescript/use-unknown-in-catch-callback-variable` wants the `unknown` annotation and `anti-slop/no-unknown-parameters` accepts an `unknown` parameter only under that name. Catch clauses still use `error`.
- `@nkzw/no-instanceof` applies only where data crosses a realm or process: `src/model`, `src/calculation`, `src/excel`, `src/host`, `src/document` and the scripts. Values there arrive from the Excel child process, workers, structured clones and host callbacks, where `instanceof` fails for another realm's objects; use a type predicate instead, such as `isDate` in `src/model/decoding.ts` or a marked value like the calculation's `NeedCell`. The grid engine, editor chrome, labs and browser tests (`src/engine`, `src/editor`, `labs`, `e2e`) ask whether a value is an element, event or error of their own page, which `instanceof` answers correctly, so the rule is off there.

### Preset rules that stay off

- **Rules ESLint already enforces** (`ESLINT_OWNED` in `oxlint.config.ts`): the core correctness rules, the TypeScript rules in the shared configuration and the React Compiler rules. Oxlint also ignores `eslint-disable` comments; ESLint reports its own unused ones.
- **House style** (`HOUSE_STYLE`): `curly`, `typescript/array-type` (the code writes `T[]`), `import/consistent-type-specifier-style` (ESLint's `consistent-type-imports` owns the form) and `unicorn/numeric-separators-style` (exact-arithmetic tests write digits as authored).

### The baseline

Oxlint found 1,299 problems in existing code when it was adopted, mostly missing `SAFETY:` comments, `typeof` outside type predicates, unsafe assertions and `shape` in names. Rather than a mass autofix, `oxlint-baseline.json` records them per file and rule, and `scripts/oxlint.mjs` fails on any finding beyond those counts, so new code meets every rule from the start. When a change fixes baselined findings, `npm run lint:oxlint -- --prune` lowers the counts; the check fails until it does, so the baseline only shrinks. Never add entries by hand or rerun `--write-baseline` to absorb new findings.

The cleanup of 2026-12-04 emptied the baseline without a mass autofix: boundaries parse their input into model types, validators read candidates as `Partial` views field by field, test fakes take the editor's own interfaces, and lookup tables are `Map`s. A few findings are the rule's intended exceptions rather than slop, and carry a disable comment that names the rule and says why:

- **The structural three-way merge** in `src/model/operation-delta.ts` walks authored JSON whatever model type holds it, so its recursion takes and returns `unknown`, and `delta` asserts back to the caller's type once.
- **Pass-through vendor surfaces**: the grid's callback type and its plugin options, which the editor hands on unread, and the vendor's `current` worksheet, whose vendor type the editor's optional-member view cannot take.
- **The boundary parser** `validateFormulaCapabilities`, whose input is the host or process data it parses.

A new disable comment needs the same kind of reason; review rejects one that silences a fixable finding.

A count per file and rule cannot tell a moved finding from a new one: fixing one finding and adding another of the same rule in the same file passes. Review covers that case.

### Probes

`src/tooling/oxlint.test.ts` (SE-QUALITY-1.2) runs Oxlint with this configuration on probe files in the scoped paths:

| Probe                                                                   | Result                                                                                                                                |
| ----------------------------------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------- |
| `return value as unknown as Workbook` in `src/model/`                   | `quality(no-chained-type-assertions)`, `anti-slop(require-safety-comment-for-type-assertion)`, `typescript(no-unsafe-type-assertion)` |
| A unit test that only calls `createWorkbook`                            | `vitest(expect-expect)`                                                                                                               |
| A unit test asserting the authored cell                                 | passes                                                                                                                                |
| `vi.mock(...)` and `it.only` in a unit test                             | `anti-slop(no-module-mocking)`, `vitest(no-focused-tests)`                                                                            |
| `test.only` without assertions and an unawaited `toBeVisible` in `e2e/` | `playwright(no-focused-test)`, `playwright(expect-expect)`, `playwright(missing-playwright-await)`                                    |
