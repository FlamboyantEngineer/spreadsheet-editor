// Types of mutation-freshness.mjs for its TypeScript tests (src/tooling/mutation-freshness.test.ts).

export interface MutantSummary {
  file: string;
  line: number;
  mutator: string;
  replacement: string;
  status: 'Survived' | 'NoCoverage';
}

export interface MutationRecord {
  version: number;
  policy: string;
  tree: string;
  commit: string;
  ref: string;
  runUrl: string;
  startedAt: string;
  completedAt: string;
  runtimeSeconds: number;
  exitCode: number;
  score: number | null;
  floor: number | null;
  killed: number;
  timeout: number;
  survived: number;
  noCoverage: number;
  errors: number;
  ignored: number;
  passed: boolean;
  problem: string | null;
  survivors: MutantSummary[];
  landedCommit?: string;
  landedRef?: string;
  landedAt?: string;
}

export interface Decision {
  action: 'run' | 'reuse';
  reason: string;
  evidence: MutationRecord | null;
}

export const FRESHNESS_WINDOW_MS: number;
export const RECORD_VERSION: number;

export function policyId(input: {
  strykerConfig: string;
  vitestConfig: string;
  lockfile: string;
}): string;

export function resultRecord(input: {
  report: string;
  exitCode: number;
  policy: string;
  tree: string;
  commit: string;
  ref: string;
  runUrl: string;
  startedAt: string;
  completedAt: string;
}): MutationRecord;

export function landedRecord(
  result: MutationRecord,
  landing: { commit: string; ref: string; landedAt: string },
): MutationRecord;

export function isRecord(value: unknown): value is MutationRecord;

export function decide(input: {
  now: number;
  policy: string;
  tree: string;
  candidate: (MutationRecord | null)[];
  landed: (MutationRecord | null)[];
}): Decision;

export function conclude(input: { decideResult: string; action: string; mutationResult: string }): {
  passed: boolean;
  summary: string;
};
