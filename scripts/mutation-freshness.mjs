// The steps of .github/workflows/mutation-freshness.yml (docs/MUTATION-TESTING.md). Records live in
// the workflow's own run history, as notice annotations on two of its jobs:
//   `Mutation run`   one `mutation-result` record per real Stryker run, pass or fail
//   `Record landed`  one `mutation-landed` record when a push lands a tested tree; keeps its time
// The decisions themselves are in scripts/lib/mutation-freshness.mjs.
//
//   node scripts/mutation-freshness.mjs policy | decide | record-result | record-landed | conclude
import { spawnSync } from 'node:child_process';
import { appendFileSync, existsSync, readFileSync } from 'node:fs';
import {
  conclude,
  decide,
  FRESHNESS_WINDOW_MS,
  isRecord,
  landedRecord,
  policyId,
  resultRecord,
} from './lib/mutation-freshness.mjs';

const REPORT = 'reports/mutation/mutation.json';
const WORKFLOW = 'mutation-freshness.yml';
const RESULT = { job: 'Mutation run', title: 'mutation-result' };
const LANDED = { job: 'Record landed', title: 'mutation-landed' };
// Runs older than the window hold nothing a check could reuse; a day more covers slow queues.
const HISTORY_MS = FRESHNESS_WINDOW_MS + 24 * 60 * 60 * 1000;
const env = process.env;

const commands = {
  policy: () => console.log(currentPolicy()),
  decide: decideStep,
  'record-result': recordResultStep,
  'record-landed': recordLandedStep,
  conclude: concludeStep,
};

const command = commands[process.argv[2]];

if (!command) {
  console.error(`Usage: node scripts/mutation-freshness.mjs ${Object.keys(commands).join(' | ')}`);
  process.exit(2);
}

command();

function currentPolicy() {
  return policyId({
    strykerConfig: readFileSync('stryker.config.mjs', 'utf8'),
    vitestConfig: readFileSync('vitest.config.ts', 'utf8'),
    lockfile: readFileSync('package-lock.json', 'utf8'),
  });
}

function decideStep() {
  const tree = required('TREE');
  const targetBranch = required('TARGET_BRANCH');
  const policy = currentPolicy();
  const decision =
    env.FORCE_RUN === 'true'
      ? { action: 'run', reason: 'A mutation run was requested.', evidence: null }
      : decide({
          now: Date.now(),
          policy,
          tree,
          // Results of this candidate's own runs: the same pull request branch or queued merge.
          candidate: records(RESULT, env.CANDIDATE_RUNS ?? '').filter(
            (entry) => entry === null || entry.tree === tree,
          ),
          landed: records(LANDED, `branch=${encodeURIComponent(targetBranch)}&event=push`),
        });

  output('action', decision.action);
  output('evidence', JSON.stringify(decision.evidence));
  summary(
    [
      `### Mutation freshness: ${decision.action === 'reuse' ? 'reusing a fresh run' : 'running Stryker'}`,
      '',
      decision.reason,
      '',
      `Candidate tree \`${tree}\`, target \`${targetBranch}\`, policy \`${policy}\`.`,
      describeEvidence(decision.evidence),
    ].join('\n'),
  );
  console.log(`${decision.action}: ${decision.reason}`);
}

function recordResultStep() {
  const record = resultRecord({
    report: existsSync(REPORT) ? readFileSync(REPORT, 'utf8') : '',
    exitCode: Number(required('EXIT_CODE')),
    policy: currentPolicy(),
    tree: required('TREE'),
    commit: required('COMMIT'),
    ref: required('REF'),
    runUrl: runUrl(),
    startedAt: required('STARTED_AT'),
    completedAt: new Date().toISOString(),
  });

  annotate(RESULT.title, record);
  summary(describeResult(record));

  if (!record.passed) {
    console.error(record.problem);
    process.exit(1);
  }
}

function recordLandedStep() {
  const tree = required('TREE');
  const policy = currentPolicy();
  // The newest run on exactly this tree, under the current policy. A landed tree whose newest run
  // failed is recorded too, so that it cannot be hidden behind an older pass.
  // This run's own mutation job counts first: a requested run on the branch itself.
  const ownRun = recordsOfRun(
    required('GITHUB_REPOSITORY'),
    { id: required('GITHUB_RUN_ID') },
    RESULT,
  );
  const result = [...ownRun, ...records(RESULT, '')].find(
    (entry) => isRecord(entry) && entry.tree === tree && entry.policy === policy,
  );

  if (!result) {
    console.log(`No mutation result for tree ${tree}; the branch keeps its previous record.`);

    return;
  }

  const landed = landedRecord(result, {
    commit: required('COMMIT'),
    ref: required('REF'),
    landedAt: new Date().toISOString(),
  });

  annotate(LANDED.title, landed);
  summary(`Recorded the run that tested tree \`${tree}\` as landed.\n${describeEvidence(landed)}`);
}

function concludeStep() {
  const verdict = conclude({
    decideResult: required('DECIDE_RESULT'),
    action: env.ACTION ?? '',
    mutationResult: required('MUTATION_RESULT'),
  });
  const evidence = env.EVIDENCE ? JSON.parse(env.EVIDENCE) : null;

  summary(
    `### Mutation freshness: ${verdict.passed ? 'passed' : 'failed'}\n\n${verdict.summary}\n${env.ACTION === 'reuse' ? describeEvidence(evidence) : ''}`,
  );
  console.log(verdict.summary);
  if (!verdict.passed) process.exit(1);
}

/**
 * The records of one kind in this workflow's completed runs within the history window, newest run
 * first: each parsed, or `null` when the job finished but its record cannot be read.
 */
function records(kind, filter) {
  const repository = required('GITHUB_REPOSITORY');
  const since = new Date(Date.now() - HISTORY_MS).toISOString();
  const found = [];

  for (let page = 1; ; page += 1) {
    const query = `status=completed&per_page=100&page=${page}&created=>=${since}${filter ? `&${filter}` : ''}`;
    const { workflow_runs: runs } = api(
      `repos/${repository}/actions/workflows/${WORKFLOW}/runs?${query}`,
    );

    for (const run of runs) found.push(...recordsOfRun(repository, run, kind));
    if (runs.length < 100) break;
  }

  return found;
}

function recordsOfRun(repository, run, kind) {
  const { jobs } = api(`repos/${repository}/actions/runs/${run.id}/jobs?per_page=100`);
  const job = jobs.find(
    (entry) => entry.name === kind.job && ['success', 'failure'].includes(entry.conclusion),
  );

  if (!job) return [];
  const annotations = api(`repos/${repository}/check-runs/${job.id}/annotations?per_page=100`);
  const notes = annotations.filter((annotation) => annotation.title === kind.title);

  // A finished job without a readable record is an unreadable result, never a missing one. The
  // landing job finishes without a record when the pushed tree was never tested.
  if (notes.length === 0) return kind === RESULT ? [null] : [];

  return notes.map((annotation) => parseRecord(annotation.message));
}

function parseRecord(message) {
  try {
    return JSON.parse(message);
  } catch {
    return null;
  }
}

function api(path) {
  const result = spawnSync('gh', ['api', path], { encoding: 'utf8', maxBuffer: 64 * 1024 * 1024 });

  if (result.status !== 0) throw new Error(`gh api ${path} failed: ${result.stderr}`);

  return JSON.parse(result.stdout);
}

/** Writes a record as a notice annotation; the survivors stay in the job summary. */
function annotate(title, record) {
  const message = JSON.stringify({ ...record, survivors: [] })
    .replaceAll('%', '%25')
    .replaceAll('\r', '%0D')
    .replaceAll('\n', '%0A');

  console.log(`::notice title=${title}::${message}`);
}

function describeEvidence(record) {
  if (!record) return '';

  return `Evidence: [Stryker run](${record.runUrl}) on \`${record.commit}\`, completed ${record.completedAt}, score ${record.score} (floor ${record.floor}), ${record.passed ? 'passed' : 'failed'}.`;
}

function describeResult(record) {
  const lines = [
    `### Mutation run ${record.passed ? 'passed' : 'failed'}`,
    '',
    record.problem ?? `Score ${record.score} meets the floor ${record.floor}.`,
    '',
    '| Score | Floor | Killed | Timeout | Survived | No coverage | Errors | Runtime |',
    '| --- | --- | --- | --- | --- | --- | --- | --- |',
    `| ${record.score} | ${record.floor} | ${record.killed} | ${record.timeout} | ${record.survived} | ${record.noCoverage} | ${record.errors} | ${record.runtimeSeconds} s |`,
    '',
    `Tree \`${record.tree}\`, commit \`${record.commit}\`, completed ${record.completedAt}. The clear-text report is in the Stryker step's log; \`npm run test:mutation\` writes the HTML report to reports/mutation/index.html.`,
  ];

  if (record.survivors.length > 0) {
    lines.push('', '<details><summary>Surviving and uncovered mutants</summary>', '');

    for (const mutant of record.survivors) {
      lines.push(
        `- \`${mutant.file}:${mutant.line}\` ${mutant.status} ${mutant.mutator}: \`${mutant.replacement.replaceAll('`', "'")}\``,
      );
    }

    lines.push('', '</details>');
  }

  return lines.join('\n');
}

function runUrl() {
  return `${env.GITHUB_SERVER_URL}/${env.GITHUB_REPOSITORY}/actions/runs/${env.GITHUB_RUN_ID}/attempts/${env.GITHUB_RUN_ATTEMPT ?? '1'}`;
}

function required(name) {
  const value = env[name];

  if (!value) {
    console.error(`${name} is not set.`);
    process.exit(2);
  }

  return value;
}

function output(name, value) {
  if (env.GITHUB_OUTPUT) {
    appendFileSync(env.GITHUB_OUTPUT, `${name}<<EOF_OUTPUT\n${value}\nEOF_OUTPUT\n`);
  }
}

function summary(markdown) {
  if (env.GITHUB_STEP_SUMMARY) appendFileSync(env.GITHUB_STEP_SUMMARY, markdown + '\n');
  else console.log(markdown);
}
