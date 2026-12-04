// `npm run lint:oxlint`: runs Oxlint (oxlint.config.ts) and holds it to oxlint-baseline.json, the
// findings that existed when Oxlint was adopted, counted per file and rule. Any finding beyond its
// count fails, and so does a count the code no longer reaches, so the baseline only shrinks
// (SE-QUALITY-1.1, docs/LINTING.md).
//
//   npm run lint:oxlint                       check
//   npm run lint:oxlint -- --prune            lower the baseline to the findings that remain
//   npm run lint:oxlint -- --write-baseline   record every current finding (adoption only)
import { spawnSync } from 'node:child_process';
import { readFileSync, writeFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import {
  baselineDocument,
  compareWithBaseline,
  countFindings,
  readBaselineCounts,
} from './lib/oxlint-baseline.mjs';

const BASELINE = new URL('../oxlint-baseline.json', import.meta.url);
const mode = process.argv[2] ?? 'check';

if (!['check', '--prune', '--write-baseline'].includes(mode)) {
  console.error(`Unknown option ${mode}.`);
  process.exit(2);
}

const findings = runOxlint();
const current = countFindings(findings);

if (mode === '--write-baseline') {
  writeBaseline(current);
  console.log(`Recorded ${findings.length} findings in oxlint-baseline.json.`);
  process.exit(0);
}

const { extra, stale, pruned } = compareWithBaseline(
  current,
  readBaselineCounts(JSON.parse(readFileSync(BASELINE, 'utf8'))),
);

if (mode === '--prune') {
  writeBaseline(pruned);
  console.log(`Pruned ${stale.length} baseline entries.`);
}

report(extra, mode === '--prune' ? [] : stale);

function runOxlint() {
  const bin = fileURLToPath(new URL('../node_modules/oxlint/bin/oxlint', import.meta.url));
  const result = spawnSync(process.execPath, [bin, '--format=json', '.'], {
    encoding: 'utf8',
    maxBuffer: 256 * 1024 * 1024,
  });

  // Oxlint exits 1 when it reports findings; anything else, or output that is not its JSON report,
  // is a broken run and never a pass.
  if (result.status !== 0 && result.status !== 1) fail(`Oxlint failed:\n${result.stderr}`);
  let parsed;

  try {
    parsed = JSON.parse(result.stdout);
  } catch {
    fail(`Oxlint printed no JSON report:\n${result.stdout}\n${result.stderr}`);
  }

  if (!Array.isArray(parsed.diagnostics) || !(parsed.number_of_files > 0)) {
    fail('Oxlint reported no files; check oxlint.config.ts.');
  }

  return parsed.diagnostics.map((diagnostic) => ({
    file: diagnostic.filename,
    // Directive findings (unused `oxlint-disable`) carry no rule code.
    rule: diagnostic.code ?? 'oxlint(directive)',
    line: diagnostic.labels?.[0]?.span?.line ?? 0,
    column: diagnostic.labels?.[0]?.span?.column ?? 0,
    message: diagnostic.message,
    help: diagnostic.help,
  }));
}

function writeBaseline(counts) {
  writeFileSync(BASELINE, JSON.stringify(baselineDocument(counts), null, 2) + '\n');
}

function report(extraGroups, staleEntries) {
  for (const { key, count, allowed } of extraGroups) {
    const [file, rule] = key.split('\t');

    console.error(`\n${file}: ${rule} — ${count} found, ${allowed} allowed by the baseline`);

    for (const finding of findings) {
      if (finding.file !== file || finding.rule !== rule) continue;
      console.error(`  ${file}:${finding.line}:${finding.column} ${finding.message}`);
      if (finding.help) console.error(`    help: ${finding.help}`);
    }
  }

  for (const { key, count, allowed } of staleEntries) {
    const [file, rule] = key.split('\t');

    console.error(
      `\n${file}: ${rule} — baseline allows ${allowed}, ${count} remain. Run \`npm run lint:oxlint -- --prune\`.`,
    );
  }

  if (extraGroups.length > 0 || staleEntries.length > 0) {
    console.error(
      `\nOxlint: ${extraGroups.length} new finding groups, ${staleEntries.length} stale baseline entries (docs/LINTING.md).`,
    );
    process.exit(1);
  }

  console.log(`Oxlint: ${findings.length} findings, all within oxlint-baseline.json.`);
}

function fail(message) {
  console.error(message);
  process.exit(1);
}
