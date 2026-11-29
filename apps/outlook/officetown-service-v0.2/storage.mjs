import { constants } from 'node:fs';
import { chmod, lstat, mkdir, open, realpath, rename } from 'node:fs/promises';
import { join, resolve } from 'node:path';
import { randomUUID } from 'node:crypto';
import { LIMITS, ServiceError, digest, requireCondition } from './protocol.mjs';

export async function privateDirectory(path) {
  const resolved = resolve(path);
  await mkdir(resolved, { recursive: true, mode: 0o700 });
  const info = await lstat(resolved);
  requireCondition(info.isDirectory() && !info.isSymbolicLink()
    && info.uid === process.getuid() && (info.mode & 0o077) === 0, 'INSECURE_STATE_DIRECTORY');
  requireCondition(await realpath(resolved) === resolved, 'SYMLINK_STATE_DIRECTORY');
  return resolved;
}

export async function readPrivateJson(path, limit = LIMITS.checkpointBytes) {
  let file;
  try { file = await open(path, constants.O_RDONLY | constants.O_NOFOLLOW); }
  catch (error) { if (error.code === 'ENOENT') return null; throw error; }
  try {
    const info = await file.stat();
    requireCondition(info.isFile() && info.uid === process.getuid()
      && (info.mode & 0o077) === 0 && info.size <= limit, 'INVALID_PRIVATE_FILE');
    return JSON.parse(await file.readFile('utf8'));
  } finally { await file.close(); }
}

export async function writePrivateJson(directory, filename, data) {
  const bytes = JSON.stringify(data);
  requireCondition(Buffer.byteLength(bytes) <= LIMITS.checkpointBytes, 'CHECKPOINT_CAPACITY');
  const temporary = join(directory, '.' + filename + '.' + randomUUID());
  const file = await open(temporary, constants.O_CREAT | constants.O_EXCL | constants.O_WRONLY
    | constants.O_NOFOLLOW, 0o600);
  try { await file.writeFile(bytes); await file.sync(); }
  finally { await file.close(); }
  await rename(temporary, join(directory, filename));
  const parent = await open(directory, constants.O_RDONLY | constants.O_DIRECTORY);
  try { await parent.sync(); } finally { await parent.close(); }
}

export async function bindConfiguration(directory, configuration) {
  const hash = digest(configuration);
  const existing = await readPrivateJson(join(directory, 'configuration.json'));
  if (existing === null) await writePrivateJson(directory, 'configuration.json', { hash, configuration });
  else if (existing.hash !== hash || digest(existing.configuration) !== hash) {
    throw new ServiceError('CONFIGURATION_CONFLICT');
  }
  return hash;
}

export async function privateSocket(path) {
  await chmod(path, 0o600);
}
