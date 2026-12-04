import { describe, expect, it } from 'vitest';
import {
  conclude,
  decide,
  FRESHNESS_WINDOW_MS,
  landedRecord,
  type MutationRecord,
  policyId,
  RECORD_VERSION,
  resultRecord,
} from '../../scripts/lib/mutation-freshness.mjs';

const HOUR = 3_600_000;
const NOW = Date.parse('2026-12-04T12:00:00.000Z');
const POLICY = 'v1-policy';
const hoursAgo = (hours: number) => new Date(NOW - hours * HOUR).toISOString();

function record(overrides: Partial<MutationRecord> = {}): MutationRecord {
  return {
    version: RECORD_VERSION,
    policy: POLICY,
    tree: 'landed-tree',
    commit: 'landed-commit',
    ref: 'refs/heads/dev',
    startedAt: hoursAgo(24.1),
    completedAt: hoursAgo(24),
    runtimeSeconds: 255,
    runUrl: 'https://example.test/runs/1',
    exitCode: 0,
    passed: true,
    score: 81.73,
    floor: 78,
    killed: 255,
    timeout: 0,
    survived: 53,
    noCoverage: 4,
    errors: 0,
    ignored: 0,
    problem: null,
    survivors: [],
    ...overrides,
  };
}

function lockfile(version: string) {
  return JSON.stringify({ packages: { 'node_modules/@stryker-mutator/core': { version } } });
}

function verdict(decideResult: string, action: string, mutationResult: string) {
  return conclude({ decideResult, action, mutationResult }).passed;
}

function decideFor(landed: (MutationRecord | null)[], candidate: (MutationRecord | null)[] = []) {
  return decide({ now: NOW, policy: POLICY, tree: 'candidate-tree', candidate, landed });
}

function report(statuses: string[], floor = 78) {
  return JSON.stringify({
    schemaVersion: '1.0',
    thresholds: { high: 90, low: 80, break: floor },
    files: {
      'src/model/formula-references.ts': {
        mutants: statuses.map((status, index) => ({
          status,
          mutatorName: 'EqualityOperator',
          replacement: 'after >= lastIndex(kind)',
          location: {
            start: { line: 160 + index, column: 1 },
            end: { line: 160 + index, column: 9 },
          },
        })),
      },
    },
  });
}

function result(statuses: string[], exitCode = 0, floor = 78) {
  return resultRecord({
    report: report(statuses, floor),
    exitCode,
    policy: POLICY,
    tree: 'candidate-tree',
    commit: 'candidate-commit',
    ref: 'refs/pull/7/merge',
    runUrl: 'https://example.test/runs/2',
    startedAt: hoursAgo(1),
    completedAt: new Date(NOW).toISOString(),
  });
}

describe('SE-QUALITY-2.1: a passing mutation run less than 168 hours old satisfies the check', () => {
  it('reuses a six-day-old pass on the target branch and links that run', () => {
    const landed = record({ completedAt: hoursAgo(6 * 24) });
    const decision = decideFor([landed]);
    expect(decision.action).toBe('reuse');
    expect(decision.evidence).toEqual(landed);
    expect(decision.reason).toBe('A passing run for the target branch completed 6.0 days ago.');
  });

  it('runs again once the pass is exactly 168 hours old', () => {
    expect(FRESHNESS_WINDOW_MS).toBe(168 * HOUR);
    expect(decideFor([record({ completedAt: hoursAgo(168) })]).action).toBe('run');
    expect(decideFor([record({ completedAt: hoursAgo(167.99) })]).action).toBe('reuse');
  });

  it('runs when nothing has been recorded and when the policy or scope changed', () => {
    expect(decideFor([])).toMatchObject({
      action: 'run',
      reason: 'No mutation run has been recorded yet.',
    });
    expect(decideFor([record({ policy: 'v1-other' })])).toMatchObject({
      action: 'run',
      reason: 'The mutation policy or scope changed since the last run.',
    });
  });

  it('never falls back to an older pass behind a newer failure or an unreadable record', () => {
    const olderPass = record({ completedAt: hoursAgo(48) });
    const newerFailure = record({
      completedAt: hoursAgo(2),
      passed: false,
      problem: 'Score 70 is below the floor 78.',
    });
    expect(decideFor([newerFailure, olderPass])).toMatchObject({
      action: 'run',
      evidence: newerFailure,
    });
    expect(decideFor([null, olderPass]).action).toBe('run');
    expect(decideFor([record({ completedAt: 'not a date' }), olderPass]).action).toBe('run');
  });

  it("decides on the candidate's own run before the target branch's", () => {
    const ownPass = record({ tree: 'candidate-tree', completedAt: hoursAgo(1) });
    const ownFailure = record({ tree: 'candidate-tree', passed: false });
    expect(decideFor([], [ownPass])).toMatchObject({ action: 'reuse', evidence: ownPass });
    expect(decideFor([record()], [ownFailure]).action).toBe('run');
  });

  it("ignores another pull request's run, so an unrelated candidate cannot refresh the clock", () => {
    const unrelated = record({ tree: 'other-pr-tree', completedAt: hoursAgo(1) });
    const stale = record({ completedAt: hoursAgo(200) });
    expect(decideFor([stale], [unrelated]).action).toBe('run');
  });
});

describe('SE-QUALITY-2.2: a mutation run records its score, counts and floor', () => {
  it('passes at or above the floor and fails below it, keeping the surviving mutants', () => {
    const passing = result([...Array<string>(8).fill('Killed'), 'Survived', 'NoCoverage']);
    expect(passing).toMatchObject({
      passed: true,
      score: 80,
      killed: 8,
      survived: 1,
      noCoverage: 1,
      problem: null,
    });
    expect(passing.survivors.map(({ line, status }) => [line, status])).toEqual([
      [168, 'Survived'],
      [169, 'NoCoverage'],
    ]);
    const below = result(['Killed', 'Killed', 'Killed', 'Survived'], 1);
    expect(below).toMatchObject({
      passed: false,
      score: 75,
      problem: 'Score 75 is below the floor 78.',
    });
  });

  it('fails an empty or unreadable report and a failed exit', () => {
    expect(result([])).toMatchObject({
      passed: false,
      problem: 'The mutation report holds no mutants.',
    });
    expect(
      resultRecord({
        report: '',
        exitCode: 1,
        policy: POLICY,
        tree: 't',
        commit: 'c',
        ref: 'r',
        runUrl: 'u',
        startedAt: hoursAgo(1),
        completedAt: hoursAgo(0),
      }).passed,
    ).toBe(false);
    expect(result(['Killed'], 1)).toMatchObject({
      passed: false,
      problem: 'Stryker exited with 1.',
    });
  });

  it('keeps the original completion time when a tested candidate lands, so later reuse cannot reset the clock', () => {
    const tested = result(['Killed', 'Killed', 'Killed', 'Killed', 'Killed']);
    const landed = landedRecord(tested, {
      commit: 'squash-commit',
      ref: 'refs/heads/dev',
      landedAt: hoursAgo(-30),
    });
    expect(landed).toMatchObject({
      completedAt: tested.completedAt,
      runUrl: tested.runUrl,
      landedCommit: 'squash-commit',
    });
    const sixDaysLater = NOW + 6 * 24 * HOUR;
    const reused = decide({
      now: sixDaysLater,
      policy: POLICY,
      tree: 'next',
      candidate: [],
      landed: [landed],
    });
    expect(reused).toMatchObject({
      action: 'reuse',
      evidence: { completedAt: tested.completedAt },
    });
    const expired = decide({
      now: NOW + 168 * HOUR,
      policy: POLICY,
      tree: 'next',
      candidate: [],
      landed: [landed],
    });
    expect(expired.action).toBe('run');
  });

  it('changes the policy when the scope, thresholds or runner versions change', () => {
    const base = {
      strykerConfig: "mutate: ['a.ts']",
      vitestConfig: 'v',
      lockfile: lockfile('10.1.1'),
    };
    const id = policyId(base);
    expect(policyId({ ...base })).toBe(id);
    expect(policyId({ ...base, strykerConfig: "mutate: ['b.ts']" })).not.toBe(id);
    expect(policyId({ ...base, lockfile: lockfile('10.2.0') })).not.toBe(id);
  });
});

describe('SE-QUALITY-2.3: the required check reports one conclusion on every event', () => {
  it('passes a deliberate reuse or a passing run and fails everything else', () => {
    expect(verdict('success', 'reuse', 'skipped')).toBe(true);
    expect(verdict('success', 'run', 'success')).toBe(true);
    expect(verdict('success', 'run', 'skipped')).toBe(false);
    expect(verdict('success', 'run', 'failure')).toBe(false);
    expect(verdict('success', 'run', 'cancelled')).toBe(false);
    expect(verdict('failure', '', 'skipped')).toBe(false);
    expect(verdict('cancelled', '', 'skipped')).toBe(false);
  });
});
