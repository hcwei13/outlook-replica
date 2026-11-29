import assert from 'node:assert/strict';
import { test, after } from 'node:test';
import { mkdtemp, mkdir, readFile, writeFile } from 'node:fs/promises';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { setTimeout as delay } from 'node:timers/promises';

const evidence = process.env.OUTLOOK_LEASE_EVIDENCE_DIRECTORY;
assert.ok(evidence, 'A fresh lab-owned evidence directory is required.');
await mkdir(evidence, { recursive: true, mode: 0o700 });
const run = await mkdtemp(join(resolve(evidence), 'lease-tests-'));
const source = resolve(process.env.OUTLOOK_LEASE_SOURCE
  ?? new URL('./lease.mjs', import.meta.url).pathname);
const { acquireLease } = await import(pathToFileURL(source).href);
const helpers = [];

async function children() {
  const contents = await readFile(`/proc/${process.pid}/task/${process.pid}/children`, 'utf8');
  return contents.trim().split(/\s+/).filter(Boolean).map(Number);
}

async function ownedLease(name) {
  const before = new Set(await children());
  const path = join(run, name + '.lock');
  const lease = await acquireLease(path);
  const added = (await children()).filter(pid => !before.has(pid));
  assert.equal(added.length, 1, 'Only the helper started by this lease is eligible for signaling.');
  const pid = added[0];
  const args = (await readFile(`/proc/${pid}/cmdline`, 'utf8')).split('\0');
  assert.equal(args[0], process.execPath);
  assert.equal(args[1], '-e');
  assert.match(args[2], /spawnSync\('\/usr\/bin\/flock'/);
  helpers.push({ pid, path });
  return { lease, path, pid };
}

async function loseHelper(selected) {
  process.kill(selected.pid, 'SIGKILL');
  for (let attempt = 0; attempt < 200; attempt += 1) {
    try { selected.lease.assertHeld(); }
    catch (error) { assert.equal(error.code, 'OWNER_FENCED'); return; }
    await delay(10);
  }
  assert.fail('Helper loss did not fence the lease within two seconds.');
}

async function boundedRelease(lease) {
  let timer;
  try {
    await Promise.race([
      lease.release(),
      new Promise((_, reject) => {
        timer = setTimeout(() => reject(new Error('release timed out after signaled helper exit')), 500);
      }),
    ]);
  } finally { clearTimeout(timer); }
}

test('helper-only SIGKILL cannot release the parent owner lock', { timeout: 30000 }, async () => {
  const selected = await ownedLease('exclusive');
  let contender;
  try {
    await loseHelper(selected);
    await assert.rejects(async () => { contender = await acquireLease(selected.path); },
      { code: 'OWNER_ALREADY_RUNNING' });
  } finally {
    if (contender) await boundedRelease(contender);
    // Baseline close failure is independently asserted by the next test.
    await boundedRelease(selected.lease).catch(() => {});
  }
});

test('release after signaled helper exit settles and allows a new owner', { timeout: 30000 }, async () => {
  const selected = await ownedLease('release');
  await loseHelper(selected);
  await boundedRelease(selected.lease);
  await boundedRelease(selected.lease); // Idempotent.
  const replacement = await acquireLease(selected.path);
  try { replacement.assertHeld(); }
  finally { await boundedRelease(replacement); }
});

after(async () => {
  await writeFile(join(run, 'runtime-environment.json'), JSON.stringify({
    node: process.version, executable: process.execPath, source, run,
    controlled_helper_signals: helpers, real_accounts: false, model_calls: 0,
  }, null, 2) + '\n', { mode: 0o600 });
});
