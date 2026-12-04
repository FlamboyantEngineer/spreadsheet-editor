# Mutation testing

`npm run test:mutation` runs [StrykerJS](https://stryker-mutator.io/docs/stryker-js/vitest-runner/) with the Vitest runner ([`stryker.config.mjs`](../stryker.config.mjs)). Stryker changes the production code in small ways (a `>` becomes `>=`, a condition becomes `false`) and runs the existing unit tests against each change. A mutant the tests do not notice "survives": the tests would also pass if the code were wrong in that way. Browser tests stay outside the loop, and `npm test`, `npm run test:changed` and watch mode never start Stryker.

## Scope and floor

The pilot mutates `src/model/formula-references.ts`: rewriting references when a formula is copied or rows and columns are inserted or deleted. Only that file is mutated; tests, fixtures and dependencies never are. Stryker works in `.stryker-tmp/` and writes `reports/mutation/index.html` and `mutation.json`; both are ignored by Git and the linters.

The first run (2026-12-04, dev `43abfb2`, Node 22, two workers) scored **81.73**: 255 mutants killed, 53 survived, 4 not covered by any test, in 4 minutes 15 seconds. The floor is `thresholds.break` in `stryker.config.mjs`, now 78: a lower score exits non-zero. `high` and `low` only color the report.

A surviving mutant names a behaviour no test pins down. For example, changing `after > lastIndex(kind)` to `after >= lastIndex(kind)` in `translateFormulaReferences` survives: no test copies a relative reference so that it lands exactly on the last row (row 1,048,576) or column (`XFD`), where the reference must stay valid instead of becoming `#REF!`. A test that copies `=A1` down 1,048,575 rows and expects `=A1048576` would kill it.

To widen the scope, add files to `mutate` once their tests are deterministic, measure, and set the floor from the measured score. Changing the scope, thresholds or runner settings changes the mutation policy and forces a fresh run.

## The `Mutation freshness` check

`.github/workflows/mutation-freshness.yml` requires a passing mutation run at least once per active week for each target branch ([specs/QUALITY.md](../specs/QUALITY.md#se-quality-2---mutation-freshness)):

| Evidence when the check runs                                                                                                                         | What happens                                                                                                                    |
| ---------------------------------------------------------------------------------------------------------------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------- |
| The newest result for this candidate, or else the newest result landed on the target branch, passed under the current policy less than 168 hours ago | The check passes in under a minute and links that run, its score and completion time.                                           |
| No result, a pass 168 hours old or older, a failed or unreadable newest result, or a changed policy                                                  | This candidate runs `npm run test:mutation`, which must pass.                                                                   |
| Stryker fails, the score is below the floor, or the report is empty or unreadable                                                                    | The check fails; the run summary lists the score and surviving mutants, and the Stryker step's log holds the clear-text report. |

- Records live in the workflow's own run history, as notice annotations read through the GitHub API. Every real run's `Mutation run` job records `mutation-result` (pass or fail) with its policy, tested tree and commit, UTC completion time, score, counts, runtime and run link; its summary lists the surviving mutants. A check that reuses a result records nothing, so reuse never moves the clock.
- A pull request's result counts only for that exact tested tree. When a push to `dev` or `main` lands a tree that has a result (a squash merge of an up-to-date pull request has the tested tree), its `Record landed` job records `mutation-landed` with the original completion time for the next pull requests. Results of other open pull requests never count.
- The policy identifier hashes `stryker.config.mjs`, `vitest.config.ts` and the locked Stryker and Vitest versions.
- The final `Mutation freshness` job passes only a deliberate reuse or a mutation job that ran and passed; a failed, cancelled or unexpectedly skipped job fails it.
- `workflow_dispatch` always runs Stryker; on `dev` or `main` the result becomes the branch's landed record.
- The check reads the last eight days of runs; anything older could not be reused anyway.
- The HTML report is not kept on CI: the repository's reference check rejects the upload action's name. `npm run test:mutation` writes it locally to `reports/mutation/index.html`.

### Branch protection

Mark **`Mutation freshness`** as a required status check in the ruleset for `dev` (and `main` if wanted), beside `check`. The check runs on `pull_request` (opened, reopened, synchronize) and on `merge_group` (`checks_requested`), so a merge queue evaluates the queued candidate. Without a merge queue the age is checked at the last pull request event: an idle pull request keeps a green check after the week ends until it is updated, which the "up to date" rule usually forces. Retargeting a pull request takes effect at its next push or reopen.
