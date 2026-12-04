import { spawnSync } from 'node:child_process';
import { copyFileSync, mkdirSync, mkdtempSync, rmSync, symlinkSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import {
  baselineDocument,
  compareWithBaseline,
  countFindings,
  readBaselineCounts,
} from '../../scripts/lib/oxlint-baseline.mjs';

const root = fileURLToPath(new URL('../../', import.meta.url));
const workbookModule = join(root, 'src/model/workbook.js');

// Probe files in the paths the configuration scopes: production source, a unit test and a browser
// test. Each lists the rules it must trip; the passing test must trip none.
const PROBES = {
  'src/model/stored-workbook.ts': {
    source: `import type { Workbook } from '${workbookModule}';

export function readStoredWorkbook(text: string): Workbook {
  const value: string = text;

  return value as unknown as Workbook;
}
`,
    rules: [
      'anti-slop(require-safety-comment-for-type-assertion)',
      'quality(no-chained-type-assertions)',
      'typescript(no-unsafe-type-assertion)',
    ],
  },
  'src/model/no-assertion.test.ts': {
    source: `import { it } from 'vitest';
import { createWorkbook } from '${workbookModule}';

it('SE-PROBE creates a workbook', () => {
  createWorkbook([['1']]);
});
`,
    rules: ['vitest(expect-expect)'],
  },
  'src/model/asserting.test.ts': {
    source: `import { expect, it } from 'vitest';
import { createWorkbook } from '${workbookModule}';

it('SE-PROBE keeps the authored cell', () => {
  expect(createWorkbook([['1']]).worksheets[0].data[0][0]).toBe('1');
});
`,
    rules: [],
  },
  'src/model/focused.test.ts': {
    source: `import { expect, it, vi } from 'vitest';
import { createWorkbook } from '${workbookModule}';

vi.mock('${workbookModule}');

it.only('SE-PROBE has one sheet', () => {
  expect(createWorkbook([['1']]).worksheets).toHaveLength(1);
});
`,
    rules: ['anti-slop(no-module-mocking)', 'vitest(no-focused-tests)'],
  },
  'e2e/probe.spec.ts': {
    source: `import { expect, test } from '@playwright/test';

test.only('opens the lab', async ({ page }) => {
  await page.goto('/');
});

test('shows the grid', async ({ page }) => {
  expect(page.getByRole('grid')).toBeVisible();
});
`,
    rules: [
      'playwright(expect-expect)',
      'playwright(missing-playwright-await)',
      'playwright(no-focused-test)',
    ],
  },
} satisfies Record<string, { source: string; rules: string[] }>;

interface OxlintReport {
  diagnostics: { filename: string; code: string }[];
}

function isReport(value: unknown): value is OxlintReport {
  return (
    typeof value === 'object' &&
    value !== null &&
    'diagnostics' in value &&
    Array.isArray(value.diagnostics)
  );
}

let workspace = '';
let findings: { file: string; rule: string }[] = [];

beforeAll(() => {
  workspace = mkdtempSync(join(tmpdir(), 'oxlint-probes-'));
  symlinkSync(join(root, 'node_modules'), join(workspace, 'node_modules'), 'junction');
  symlinkSync(join(root, 'tools'), join(workspace, 'tools'), 'junction');
  for (const file of ['oxlint.config.ts', 'tsconfig.json']) {
    copyFileSync(join(root, file), join(workspace, file));
  }
  for (const [file, { source }] of Object.entries(PROBES)) {
    mkdirSync(dirname(join(workspace, file)), { recursive: true });
    writeFileSync(join(workspace, file), source);
  }
  const result = spawnSync(
    process.execPath,
    [join(root, 'node_modules/oxlint/bin/oxlint'), '--format=json', '.'],
    { cwd: workspace, encoding: 'utf8' },
  );
  const report: unknown = JSON.parse(result.stdout);
  if (!isReport(report)) throw new Error(`Oxlint printed no report: ${result.stderr}`);
  findings = report.diagnostics.map(({ filename, code }) => ({ file: filename, rule: code }));
}, 30_000);

afterAll(() => {
  rmSync(workspace, { recursive: true, force: true });
});

describe('SE-QUALITY-1.1: Oxlint findings never grow', () => {
  const baseline = readBaselineCounts({
    description: '',
    findings: { 'src/a.ts': { 'quality(no-chained-type-assertions)': 2 } },
  });

  it('allows the recorded findings and fails one more, in a known file or a new one', () => {
    const within = countFindings([
      { file: 'src/a.ts', rule: 'quality(no-chained-type-assertions)' },
      { file: 'src/a.ts', rule: 'quality(no-chained-type-assertions)' },
    ]);
    expect(compareWithBaseline(within, baseline)).toMatchObject({ extra: [], stale: [] });
    const grown = countFindings([
      ...Array.from({ length: 3 }, () => ({
        file: 'src/a.ts',
        rule: 'quality(no-chained-type-assertions)',
      })),
      { file: 'src/b.ts', rule: 'vitest(expect-expect)' },
    ]);
    expect(compareWithBaseline(grown, baseline).extra).toEqual([
      { key: 'src/a.ts\tquality(no-chained-type-assertions)', count: 3, allowed: 2 },
      { key: 'src/b.ts\tvitest(expect-expect)', count: 1, allowed: 0 },
    ]);
  });

  it('reports a count the code no longer reaches and prunes it without raising any', () => {
    const fixed = countFindings([
      { file: 'src/a.ts', rule: 'quality(no-chained-type-assertions)' },
    ]);
    const { stale, pruned } = compareWithBaseline(fixed, baseline);
    expect(stale).toEqual([
      { key: 'src/a.ts\tquality(no-chained-type-assertions)', count: 1, allowed: 2 },
    ]);
    expect(baselineDocument(pruned).findings).toEqual({
      'src/a.ts': { 'quality(no-chained-type-assertions)': 1 },
    });
  });
});

describe('SE-QUALITY-1.2: the configured rules reject unsupported evidence', () => {
  it.each(Object.entries(PROBES))('%s trips exactly its rules', (file, { rules }) => {
    const tripped = [
      ...new Set(findings.filter((finding) => finding.file === file).map(({ rule }) => rule)),
    ];
    expect(tripped.sort()).toEqual(rules);
  });
});
