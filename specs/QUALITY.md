# Quality Gates

Checks on the repository's own code and tests that run beside the unit and browser tests. They protect the evidence the other specs rely on: that tests assert behaviour and that they would notice a broken implementation.

## SE-QUALITY-1 - Static anti-slop checks

### SE-QUALITY-1.1 - Oxlint findings never grow

`npm run lint` runs ESLint and then Oxlint (`oxlint.config.ts`): the Cloudflare preset plus the vendored anti-slop rules it lacks, Vitest assertion and focus rules on unit tests and Playwright rules on browser tests. A finding fails unless `oxlint-baseline.json`, the findings recorded when Oxlint was adopted, allows it for that file and rule, and a baseline count the code no longer reaches fails until it is pruned. A broken Oxlint run or a run that lints no files fails. [docs/LINTING.md](../docs/LINTING.md) records the owner of each rule.

Implementation: `scripts/oxlint.mjs`, `scripts/lib/oxlint-baseline.mjs`

Verification: `src/tooling/oxlint.test.ts`; npm run lint:oxlint runs in the gates.

### SE-QUALITY-1.2 - The configured rules reject unsupported evidence

In production source a chained assertion such as `value as unknown as Workbook` fails, and every other non-const assertion needs a `SAFETY:` comment stating its invariant. A unit test without an assertion, a focused unit test and module mocking fail under the Vitest rules; a browser test without an assertion, a focused browser test and an unawaited web-first assertion fail under the Playwright rules. A unit test that asserts behaviour passes. The Vitest rules never apply to browser tests, nor the Playwright rules to unit tests.

Implementation: `oxlint.config.ts`, `tools/oxlint/anti-slop/index.ts`

Verification: `src/tooling/oxlint.test.ts`

## SE-QUALITY-2 - Mutation freshness

### SE-QUALITY-2.1 - A recent passing mutation run satisfies the check

The `Mutation freshness` check passes a pull request or queued merge when the newest mutation result for exactly its candidate tree, or else the newest result landed on its target branch, passed under the current mutation policy and completed less than 168 hours earlier. Otherwise the candidate runs `npm run test:mutation` and must pass. An older pass never stands in for a newer failure or an unreadable newest record, and a run on an unmerged candidate counts only for that candidate.

Implementation: `scripts/lib/mutation-freshness.mjs`, `scripts/mutation-freshness.mjs`, `.github/workflows/mutation-freshness.yml`

Verification: `src/tooling/mutation-freshness.test.ts`

### SE-QUALITY-2.2 - Every run records its result

Every real StrykerJS run records its policy, tested tree and commit, UTC completion time, score, floor, killed, survived and uncovered counts, runtime, surviving mutants and a link to the run. An empty or unreadable report, a non-zero exit or a score below the floor in `stryker.config.mjs` is a failure. When a tested tree lands on the target branch the branch keeps that record with its original completion time; a check that reuses a record records nothing. The policy identifier changes with the mutation scope, runner settings, thresholds and the locked Stryker and Vitest versions.

Implementation: `scripts/lib/mutation-freshness.mjs`, `stryker.config.mjs`, `.github/workflows/mutation-freshness.yml`

Verification: `src/tooling/mutation-freshness.test.ts`

### SE-QUALITY-2.3 - One conclusion on every event

The final `Mutation freshness` job reports on every pull request and merge-queue event: it passes a deliberate reuse with no mutation job, or a mutation job that ran and passed, and fails when the decision failed or was cancelled, when a required run was skipped, failed or was cancelled.

Implementation: `scripts/lib/mutation-freshness.mjs`, `.github/workflows/mutation-freshness.yml`

Verification: `src/tooling/mutation-freshness.test.ts`
