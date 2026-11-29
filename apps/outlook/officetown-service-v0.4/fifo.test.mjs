import assert from 'node:assert/strict';
import { execFileSync, fork } from 'node:child_process';
import { constants } from 'node:fs';
import { lstat, mkdir, mkdtemp, open, readdir } from 'node:fs/promises';
import { join, resolve } from 'node:path';
import test from 'node:test';
import { acquireLease } from './lease.mjs';
import { digest } from './protocol.mjs';

const evidence = process.env.OUTLOOK_SERVICE_EVIDENCE_DIRECTORY;
assert.ok(evidence, 'Fresh lab evidence is required.');
await mkdir(evidence, { recursive: true, mode: 0o700 });
const run = await mkdtemp(join(resolve(evidence), 'fifo-tests-'));

async function probeStartup(stateDirectory, fifo) {
  const child = fork(new URL('./fifo-child.mjs', import.meta.url), [stateDirectory], {
    execPath: process.execPath, env: { PATH: '/usr/bin:/bin' },
    stdio: ['ignore', 'ignore', 'pipe', 'ipc'],
  });
  let exceededDeadline = false;
  let result;
  let stderr = '';
  let releaseBlockedOpen = Promise.resolve();
  let admissionTimer;
  const cleanupTimer = setTimeout(() => child.kill('SIGKILL'), 10000);
  child.stderr.on('data', chunk => { stderr += chunk.toString(); });
  child.on('message', message => {
    if (message.phase === 'result') result = message.code;
    if (message.phase !== 'starting') return;
    admissionTimer = setTimeout(() => {
      exceededDeadline = true;
      // The unpatched reader blocks in open(). Supply a writer only after the
      // admission deadline so it can reject via fstat and release/join its lease
      // helper normally. We still wait for the probe process's close below.
      releaseBlockedOpen = open(fifo, constants.O_WRONLY | constants.O_NONBLOCK)
        .then(file => file.close()).catch(() => { child.kill('SIGKILL'); });
    }, 2000);
  });
  try {
    const outcome = await new Promise((resolveExit, rejectExit) => {
      child.once('error', rejectExit);
      child.once('close', (code, signal) => resolveExit({ code, signal }));
    });
    await releaseBlockedOpen;
    assert.deepEqual(outcome, { code: 0, signal: null }, stderr);
    assert.equal(result, 'INVALID_PRIVATE_FILE', stderr);
    return exceededDeadline;
  } finally {
    clearTimeout(admissionTimer);
    clearTimeout(cleanupTimer);
  }
}

for (const filename of ['configuration.json', 'checkpoint-key.json',
  'mailbox-' + digest('npc-a-mailbox') + '.json']) {
  test(`startup promptly refuses a FIFO at ${filename} and releases its lease`, { timeout: 30000 }, async () => {
    const stateDirectory = await mkdtemp(join(run, 'private-'));
    const fifo = join(stateDirectory, filename);
    execFileSync('/usr/bin/mkfifo', ['--mode=0600', fifo]);
    const original = await lstat(fifo);
    const exceededDeadline = await probeStartup(stateDirectory, fifo);
    // Joining the probe is not sufficient if its lease helper survived. Actual
    // reacquisition verifies that no startup owner retains the original lock.
    const lease = await acquireLease(join(stateDirectory, 'owner.lock'));
    await lease.release();
    const current = await lstat(fifo);
    assert.equal(current.isFIFO(), true);
    assert.equal(current.ino, original.ino);
    assert.equal(current.dev, original.dev);
    assert.deepEqual((await readdir(stateDirectory)).sort(), [filename, 'owner.lock'].sort());
    assert.equal(exceededDeadline, false, 'private-file admission blocked until the fixture supplied a FIFO writer');
  });
}
