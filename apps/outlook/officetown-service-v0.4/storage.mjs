import { constants } from 'node:fs';
import { chmod, link, lstat, mkdir, open, realpath, rename, unlink } from 'node:fs/promises';
import { join, resolve } from 'node:path';
import { randomUUID } from 'node:crypto';
import { LIMITS, ServiceError, digest, fields, requireCondition } from './protocol.mjs';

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
  try { file = await open(path, constants.O_RDONLY | constants.O_NOFOLLOW | constants.O_NONBLOCK); }
  catch (error) { if (error.code === 'ENOENT') return null; throw error; }
  try {
    const info = await file.stat();
    requireCondition(info.isFile() && info.uid === process.getuid()
      && (info.mode & 0o077) === 0 && info.size <= limit, 'INVALID_PRIVATE_FILE');
    return JSON.parse(await file.readFile('utf8'));
  } finally { await file.close(); }
}

function serialize(data) {
  const bytes = JSON.stringify(data);
  requireCondition(Buffer.byteLength(bytes) <= LIMITS.checkpointBytes, 'CHECKPOINT_CAPACITY');
  return bytes;
}

function validateFilename(filename) {
  requireCondition(typeof filename === 'string' && /^[a-zA-Z0-9][a-zA-Z0-9._-]{0,255}$/.test(filename),
    'INVALID_PRIVATE_FILENAME');
}

async function syncDirectory(directory) {
  const parent = await open(directory, constants.O_RDONLY | constants.O_DIRECTORY);
  try { await parent.sync(); } finally { await parent.close(); }
}

async function removeOwned({ path, dev, ino }) {
  let info;
  try { info = await lstat(path); }
  catch (error) { if (error.code === 'ENOENT') return; throw error; }
  requireCondition(info.isFile() && info.dev === dev && info.ino === ino, 'PRIVATE_FILE_REPLACED');
  await unlink(path);
}

async function stageFile(directory, filename, bytes) {
  const temporary = join(directory, '.' + filename + '.' + randomUUID());
  const file = await open(temporary, constants.O_CREAT | constants.O_EXCL | constants.O_WRONLY
    | constants.O_NOFOLLOW, 0o600);
  let owned;
  try {
    const { dev, ino } = await file.stat();
    owned = { path: temporary, dev, ino };
    await file.writeFile(bytes);
    await file.sync();
    await file.close();
    return owned;
  } catch (error) {
    await file.close().catch(() => {});
    if (!owned) throw new ServiceError('PRIVATE_FILE_CLEANUP_INCOMPLETE');
    try { await removeOwned(owned); }
    catch { throw new ServiceError('PRIVATE_FILE_CLEANUP_INCOMPLETE'); }
    throw error;
  }
}

export async function writePrivateJson(directory, filename, data) {
  validateFilename(filename);
  const bytes = serialize(data);
  const temporary = await stageFile(directory, filename, bytes);
  try {
    await rename(temporary.path, join(directory, filename));
    await syncDirectory(directory);
    return Buffer.byteLength(bytes);
  } finally {
    try { await removeOwned(temporary); }
    catch { throw new ServiceError('PRIVATE_FILE_CLEANUP_INCOMPLETE'); }
  }
}

// No replacement is permitted during bootstrap. The caller supplies files in
// dependency order (configuration, key, checkpoints); rollback reverses it.
export async function publishInitialFiles(directory, documents, assertHeld) {
  const staged = documents.map(({ filename, data }) => {
    validateFilename(filename);
    return { filename, bytes: serialize(data) };
  });
  requireCondition(new Set(staged.map(item => item.filename)).size === staged.length, 'INVALID_PRIVATE_FILENAME');
  const published = [];
  try {
    if (staged.length === 0) assertHeld();
    for (const { filename, bytes } of staged) {
      assertHeld();
      const temporary = await stageFile(directory, filename, bytes);
      try {
        const path = join(directory, filename);
        await link(temporary.path, path);
        // Record ownership before any later operation can fail.
        published.push({ ...temporary, path });
      } finally {
        try { await removeOwned(temporary); }
        catch { throw new ServiceError('PRIVATE_FILE_CLEANUP_INCOMPLETE'); }
      }
      await syncDirectory(directory);
      assertHeld();
    }
  } catch (error) {
    try {
      for (const owned of published.reverse()) {
        await removeOwned(owned);
        await syncDirectory(directory);
      }
    } catch { throw new ServiceError('STARTUP_ROLLBACK_INCOMPLETE'); }
    throw error;
  }
}

export async function bindConfiguration(directory, configuration) {
  const hash = digest(configuration);
  const existing = await readPrivateJson(join(directory, 'configuration.json'));
  if (existing !== null && (!fields(existing, ['hash', 'configuration'])
      || existing.hash !== hash || digest(existing.configuration) !== hash)) {
    throw new ServiceError('CONFIGURATION_CONFLICT');
  }
  return { hash, missing: existing === null };
}

export async function privateSocket(path) {
  await chmod(path, 0o600);
}
