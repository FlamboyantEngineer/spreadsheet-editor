// Types of oxlint-baseline.mjs for its TypeScript tests (src/tooling/oxlint.test.ts).

export interface BaselineDocument {
  description: string;
  findings: Record<string, Record<string, number>>;
}

export interface CountChange {
  key: string;
  count: number;
  allowed: number;
}

export function countFindings(findings: { file: string; rule: string }[]): Map<string, number>;

export function compareWithBaseline(
  current: Map<string, number>,
  baseline: Map<string, number>,
): { extra: CountChange[]; stale: CountChange[]; pruned: Map<string, number> };

export function readBaselineCounts(document: BaselineDocument): Map<string, number>;

export function baselineDocument(counts: Map<string, number>): BaselineDocument;
