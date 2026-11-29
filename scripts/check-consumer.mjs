#!/usr/bin/env node
// The packed-consumer check (README, Tested set): packs the built package, installs it into an
// empty consumer beside the tested set and the git pin, with strict peers and no overrides, then
// installs again from the consumer's lock with `npm ci`. Each package the editor shares with the
// host must be installed once, and the headless entries must load in Node. Needs the built
// package (`npm run build`).

import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { mkdtemp, readdir, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';

const root = fileURLToPath(new URL('../', import.meta.url));
const npmCli = process.env.npm_execpath;
const runNpm = (args, options) =>
  execFileSync(npmCli ? process.execPath : 'npm', npmCli ? [npmCli, ...args] : args, {
    encoding: 'utf8',
    ...options,
  });
const packTarball = (cwd, destination) =>
  JSON.parse(
    runNpm(['pack', '--json', '--ignore-scripts', '--pack-destination', destination], { cwd }),
  )[0];
const read = async (path) => JSON.parse(await readFile(path, 'utf8'));
const manifest = await read(join(root, 'package.json'));
const tested = await read(join(root, 'scripts/tested-set.json'));

const pins = Object.fromEntries(
  tested.pinned.map((name) => {
    const pin = manifest.devDependencies[name];
    assert.match(pin ?? '', /^git\+https:\/\/.+#[0-9a-f]{40}$/, `${name} is not pinned by commit.`);
    return [name, pin];
  }),
);
// Each peer the tested set names must be one the package accepts exactly as tested.
for (const [name, version] of Object.entries(tested.packages)) {
  const range = manifest.peerDependencies[name];
  if (range && /^\d/.test(range))
    assert.equal(range, version, `${name}: peer ${range}, tested ${version}.`);
}

// Record all shared package copies in one pass, including nested installations.
async function findSharedCopies(directory, copies) {
  const modules = join(directory, 'node_modules');
  const entries = await readdir(modules, { withFileTypes: true }).catch(() => []);
  for (const entry of entries) {
    if (!entry.isDirectory() && !entry.isSymbolicLink()) continue;
    const scoped = entry.name.startsWith('@');
    const names = scoped
      ? (await readdir(join(modules, entry.name))).map((each) => `${entry.name}/${each}`)
      : [entry.name];
    for (const each of names) {
      const location = join(modules, each);
      copies.get(each)?.push(location);
      await findSharedCopies(location, copies);
    }
  }
}

const consumer = await mkdtemp(join(tmpdir(), 'spreadsheet-editor-consumer-'));
try {
  const { filename } = packTarball(root, consumer);
  await writeFile(
    join(consumer, 'package.json'),
    JSON.stringify({
      name: 'consumer',
      private: true,
      type: 'module',
      dependencies: {
        [manifest.name]: `file:./${filename}`,
        ...pins,
        ...tested.packages,
      },
    }),
  );
  const strict = ['--strict-peer-deps', '--no-audit', '--no-fund'];
  runNpm(['install', ...strict], { cwd: consumer, stdio: 'inherit' });
  await rm(join(consumer, 'node_modules'), { recursive: true });
  runNpm(['ci', ...strict], { cwd: consumer, stdio: 'inherit' });

  const sharedCopies = new Map(tested.shared.map((name) => [name, []]));
  await findSharedCopies(consumer, sharedCopies);
  for (const [name, copies] of sharedCopies) {
    assert.equal(
      copies.length,
      1,
      `${name} is installed ${copies.length} times: ${copies.join(', ')}`,
    );
  }
  await writeFile(
    join(consumer, 'consumer.mjs'),
    `
    import assert from 'node:assert/strict';
    const model = await import('${manifest.name}/model');
    const document = await import('${manifest.name}/document');
    assert.equal(typeof model.createWorkbook, 'function');
    assert.equal(typeof document.createDocumentInsertion, 'function');
    `,
  );
  execFileSync(process.execPath, [join(consumer, 'consumer.mjs')], {
    cwd: consumer,
    stdio: 'inherit',
  });
  console.log(
    `The packed package installs strictly beside the tested set, sharing ${tested.shared.length} packages.`,
  );
} finally {
  await rm(consumer, { recursive: true, force: true });
}
