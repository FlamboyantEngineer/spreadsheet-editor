// The decisions behind the `Mutation freshness` check (docs/MUTATION-TESTING.md, SE-QUALITY-2).
// Everything here is pure: the workflow script (scripts/mutation-freshness.mjs) gathers the records
// from the workflow's run history and the clock, and these functions decide.

import { createHash } from 'node:crypto';

/** A passing run older than this no longer satisfies the check: seven days, in milliseconds. */
export const FRESHNESS_WINDOW_MS = 168 * 60 * 60 * 1000;

/** Bumped when the record format or the decision rules change, which voids older records. */
export const RECORD_VERSION = 1;

const FIELDS = ['policy', 'tree', 'commit', 'completedAt', 'runUrl', 'passed', 'score'];

/**
 * The mutation policy: Stryker's configuration (scope, runner settings, thresholds), the Vitest
 * configuration it runs, and the locked versions of Stryker, its runner and Vitest. A record made
 * under another policy never counts.
 */
export function policyId({ strykerConfig, vitestConfig, lockfile }) {
  const lock = JSON.parse(lockfile);
  const versions = ['@stryker-mutator/core', '@stryker-mutator/vitest-runner', 'vitest'].map(
    (name) => `${name}@${lock.packages?.[`node_modules/${name}`]?.version ?? 'missing'}`,
  );
  const hash = createHash('sha256');

  for (const part of [String(RECORD_VERSION), strykerConfig, vitestConfig, ...versions]) {
    hash.update(part).update('\0');
  }

  return `v${RECORD_VERSION}-${hash.digest('hex').slice(0, 16)}`;
}

/**
 * The result record of one completed Stryker run, from its JSON report. An empty or unreadable
 * report, a failed exit or a score below the floor make a failed record; only a real run makes a
 * record at all.
 */
export function resultRecord({
  report,
  exitCode,
  policy,
  tree,
  commit,
  ref,
  runUrl,
  startedAt,
  completedAt,
}) {
  const counts = { killed: 0, timeout: 0, survived: 0, noCoverage: 0, errors: 0, ignored: 0 };
  const survivors = [];
  let reportError = null;
  let floor = null;

  try {
    const parsed = JSON.parse(report);

    floor = Number.isFinite(parsed.thresholds?.break) ? parsed.thresholds.break : null;

    for (const [file, { mutants }] of Object.entries(parsed.files ?? {})) {
      for (const mutant of mutants) {
        const key = STATUS_COUNTS[mutant.status];

        if (key) counts[key] += 1;
        if (mutant.status === 'Survived' || mutant.status === 'NoCoverage') {
          survivors.push({
            file,
            line: mutant.location.start.line,
            mutator: mutant.mutatorName,
            replacement: mutant.replacement ?? '',
            status: mutant.status,
          });
        }
      }
    }
  } catch (error) {
    reportError = `Unreadable mutation report: ${error.message}`;
  }

  const detected = counts.killed + counts.timeout;
  const valid = detected + counts.survived + counts.noCoverage;
  const score = valid > 0 ? Math.round((detected / valid) * 10000) / 100 : null;

  if (!reportError && score === null) reportError = 'The mutation report holds no mutants.';
  const belowFloor = score !== null && floor !== null && score < floor;

  return {
    version: RECORD_VERSION,
    policy,
    tree,
    commit,
    ref,
    runUrl,
    startedAt,
    completedAt,
    runtimeSeconds: Math.round((Date.parse(completedAt) - Date.parse(startedAt)) / 1000),
    exitCode,
    score,
    floor,
    ...counts,
    passed: exitCode === 0 && !reportError && floor !== null && !belowFloor,
    problem:
      reportError ??
      (floor === null ? 'The report records no break threshold.' : null) ??
      (belowFloor ? `Score ${score} is below the floor ${floor}.` : null) ??
      (exitCode === 0 ? null : `Stryker exited with ${exitCode}.`),
    survivors,
  };
}

const STATUS_COUNTS = {
  Killed: 'killed',
  Timeout: 'timeout',
  Survived: 'survived',
  NoCoverage: 'noCoverage',
  CompileError: 'errors',
  RuntimeError: 'errors',
  Ignored: 'ignored',
};

/**
 * The record a target branch keeps when a tested candidate lands on it: the same run, completion
 * time and score, plus the commit it landed as. Recording a merge never moves the clock.
 */
export function landedRecord(result, { commit, ref, landedAt }) {
  return { ...result, landedCommit: commit, landedRef: ref, landedAt };
}

/** Whether a parsed annotation is a record this version can trust. */
export function isRecord(value) {
  if (value?.version !== RECORD_VERSION) return false;

  return FIELDS.every((field) => field in value) && Number.isFinite(Date.parse(value.completedAt));
}

/**
 * What the check does for one candidate.
 *
 * `candidate` lists the records of runs on exactly this candidate's tree; `landed` lists the
 * target branch's landed records. Each list is newest run first, and an entry is either a
 * record or `null` for a finished run whose record could not be read. Only the newest entry of a list counts:
 * an older pass never hides a newer failure, and an unreadable newest entry needs a real run.
 */
export function decide({ now, policy, tree, candidate, landed }) {
  const own = newest(candidate, policy, (record) => record.tree === tree);

  if (own.unreadable) return run('The newest result for this candidate could not be read.');
  if (own.record) return judge(own.record, now, 'this candidate');
  const target = newest(landed, policy, () => true);

  if (target.unreadable) return run('The newest landed result could not be read.');
  if (target.record) return judge(target.record, now, 'the target branch');

  return run(
    target.otherPolicy || own.otherPolicy
      ? 'The mutation policy or scope changed since the last run.'
      : 'No mutation run has been recorded yet.',
  );
}

function newest(entries, policy, belongs) {
  let otherPolicy = false;

  for (const entry of entries) {
    // A record of another format version was made under other rules, like another policy.
    if (entry?.version !== undefined && entry.version !== RECORD_VERSION) {
      otherPolicy = true;
      continue;
    }

    if (!isRecord(entry)) return { unreadable: true, otherPolicy };
    if (!belongs(entry)) continue;
    if (entry.policy !== policy) {
      otherPolicy = true;
      continue;
    }

    return { record: entry, otherPolicy };
  }

  return { otherPolicy };
}

function judge(record, now, source) {
  if (!record.passed) {
    return run(
      `The newest run for ${source} failed (${record.problem ?? 'no reason recorded'}).`,
      record,
    );
  }

  const age = now - Date.parse(record.completedAt);

  if (age < 0) return run(`The newest run for ${source} completes in the future.`, record);
  if (age >= FRESHNESS_WINDOW_MS) {
    return run(`The newest passing run for ${source} is ${formatAge(age)} old.`, record);
  }

  return {
    action: 'reuse',
    reason: `A passing run for ${source} completed ${formatAge(age)} ago.`,
    evidence: record,
  };
}

function run(reason, evidence = null) {
  return { action: 'run', reason, evidence };
}

function formatAge(milliseconds) {
  const hours = milliseconds / 3_600_000;

  return hours < 48 ? `${hours.toFixed(1)} hours` : `${(hours / 24).toFixed(1)} days`;
}

/**
 * The required check's conclusion from the jobs before it. A reuse passes only when the mutation
 * job was skipped on purpose; a run passes only when the mutation job ran and passed. Anything else,
 * including a failed or cancelled decision, fails.
 */
export function conclude({ decideResult, action, mutationResult }) {
  if (decideResult !== 'success')
    return { passed: false, summary: `The freshness decision ${decideResult}.` };
  if (action === 'reuse') {
    return mutationResult === 'skipped'
      ? { passed: true, summary: 'Reused a fresh passing mutation run.' }
      : {
          passed: false,
          summary: `Expected no mutation run for a reuse, but it ${mutationResult}.`,
        };
  }

  if (action === 'run') {
    if (mutationResult === 'success') return { passed: true, summary: 'The mutation run passed.' };
    if (mutationResult === 'skipped') {
      return { passed: false, summary: 'A mutation run was required but the job was skipped.' };
    }

    return { passed: false, summary: `The required mutation run ${mutationResult}.` };
  }

  return { passed: false, summary: `Unknown freshness decision "${action}".` };
}
