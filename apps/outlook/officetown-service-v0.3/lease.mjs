import { spawn } from 'node:child_process';
import { constants } from 'node:fs';
import { open } from 'node:fs/promises';
import { ServiceError, requireCondition } from './protocol.mjs';

// Parent and helper share the locked open-file description. Helper loss fences
// admission but cannot release the parent's lock during an awaited state write.
export async function acquireLease(path) {
  // Keep the validated descriptor until the caller has drained its writes and
  // explicitly releases the lease. flock never resolves a caller-supplied path.
  const file = await open(path, constants.O_CREAT | constants.O_RDWR | constants.O_NOFOLLOW, 0o600);
  let helper;
  let released = false;
  let lost = false;
  let releasePromise;

  function helperExited() {
    return helper.exitCode !== null || helper.signalCode !== null;
  }

  async function stopHelper(terminate = false) {
    if (!helper || helper.pid === undefined || helperExited()) return;
    const exited = new Promise(resolve => helper.once('exit', resolve));
    helper.stdin.end();
    if (terminate) helper.kill('SIGTERM');
    await exited;
  }

  try {
    const info = await file.stat();
    requireCondition(info.isFile() && info.uid === process.getuid()
      && info.nlink === 1 && (info.mode & 0o077) === 0, 'INSECURE_LEASE_FILE');
    helper = spawn(process.execPath, ['-e', `
      const {spawnSync} = require('node:child_process');
      const lock = spawnSync('/usr/bin/flock', ['--nonblock', '--exclusive', '3'],
        {stdio: ['ignore', 'ignore', 'ignore', 3]});
      if (lock.status !== 0) process.exit(lock.status === 1 ? 73 : 74);
      process.stdout.write('locked\\n');
      process.stdin.resume();
      process.stdin.on('end', () => process.exit(0));
    `], { stdio: ['pipe', 'pipe', 'pipe', file.fd], env: { PATH: '/usr/bin:/bin' } });
    helper.stdin.on('error', () => { if (!released) lost = true; });
    helper.on('error', () => { if (!released) lost = true; });
    helper.on('exit', () => { if (!released) lost = true; });
    await new Promise((resolve, reject) => {
      const timer = setTimeout(() => reject(new ServiceError('OWNER_LEASE_UNAVAILABLE')), 5000);
      const finish = (error) => { clearTimeout(timer); error ? reject(error) : resolve(); };
      helper.once('error', () => finish(new ServiceError('OWNER_LEASE_UNAVAILABLE')));
      helper.once('exit', code => finish(new ServiceError(code === 73 ? 'OWNER_ALREADY_RUNNING' : 'OWNER_LEASE_UNAVAILABLE')));
      let output = '';
      helper.stdout.on('data', chunk => {
        output += chunk.toString();
        if (output === 'locked\n') finish();
        else if (output.length >= 7) finish(new ServiceError('OWNER_LEASE_UNAVAILABLE'));
      });
    });
  } catch (error) {
    released = true;
    try { await stopHelper(true); }
    finally { await file.close(); }
    throw error;
  }
  return {
    assertHeld() {
      if (released || lost || helperExited()) throw new ServiceError('OWNER_FENCED');
    },
    release() {
      if (releasePromise) return releasePromise;
      released = true;
      releasePromise = (async () => {
        try { await stopHelper(); }
        finally { await file.close(); }
      })();
      return releasePromise;
    },
  };
}
