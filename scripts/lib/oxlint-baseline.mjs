// How `npm run lint:oxlint` holds Oxlint to oxlint-baseline.json (SE-QUALITY-1.1). Counts are kept per
// file and rule, as `<file>\t<rule>` keys.

/** Counts findings per file and rule. */
export function countFindings(findings) {
  const counts = new Map();

  for (const { file, rule } of findings) {
    const key = `${file}\t${rule}`;

    counts.set(key, (counts.get(key) ?? 0) + 1);
  }

  return counts;
}

/**
 * Compares current counts with the baseline: `extra` lists the groups with more findings than the
 * baseline allows, `stale` the baseline entries the code no longer reaches, and `pruned` the
 * baseline lowered to what remains (never raised).
 */
export function compareWithBaseline(current, baseline) {
  const extra = [];
  const stale = [];
  const pruned = new Map();

  for (const [key, count] of current) {
    const allowed = baseline.get(key) ?? 0;

    if (count > allowed) extra.push({ key, count, allowed });
  }

  for (const [key, allowed] of baseline) {
    const count = current.get(key) ?? 0;

    if (count < allowed) stale.push({ key, count, allowed });
    if (Math.min(count, allowed) > 0) pruned.set(key, Math.min(count, allowed));
  }

  return { extra, stale, pruned };
}

/** The baseline document's counts. */
export function readBaselineCounts(document) {
  const counts = new Map();

  for (const [file, rules] of Object.entries(document.findings)) {
    for (const [rule, count] of Object.entries(rules)) counts.set(`${file}\t${rule}`, count);
  }

  return counts;
}

/** The baseline document for these counts, sorted for stable diffs. */
export function baselineDocument(counts) {
  const findings = {};
  const keys = [...counts.keys()].sort((a, b) => (a < b ? -1 : a > b ? 1 : 0));

  for (const key of keys) {
    const [file, rule] = key.split('\t');

    findings[file] ??= {};
    findings[file][rule] = counts.get(key);
  }

  return {
    description:
      'Oxlint findings present when Oxlint was adopted, per file and rule. Never add entries: fix the finding. `npm run lint:oxlint -- --prune` lowers counts after fixes.',
    findings,
  };
}
