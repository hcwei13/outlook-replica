// Shared startup gate for all supported local owners. Host-only; no NPC tool.
import { createHash, createHmac, timingSafeEqual } from 'node:crypto';
import { constants } from 'node:fs';
import { lstat, open, readdir, realpath } from 'node:fs/promises';
import { dirname, join, resolve } from 'node:path';
import { canonical, digest, fields, requireCondition } from './protocol.mjs';

export const RETIRED = 'authority-retired.json';
export const PENDING = 'authority-pending.json';
const validHash = value => typeof value === 'string' && /^[a-f0-9]{64}$/.test(value);

export async function strictJson(path, limit = 524288) {
  let handle;
  try { handle = await open(path, constants.O_RDONLY | constants.O_NOFOLLOW | constants.O_NONBLOCK); }
  catch (error) { if (error.code === 'ENOENT') return null; throw error; }
  try {
    const info = await handle.stat();
    requireCondition(info.isFile() && info.nlink === 1 && info.uid === process.getuid()
      && (info.mode & 0o077) === 0 && info.size <= limit, 'AUTHORITY_FILE_INVALID');
    return JSON.parse(await handle.readFile('utf8'));
  } finally { await handle.close(); }
}

export function signAuthority(key, body) {
  return { body, mac: createHmac('sha256', key).update(canonical(body)).digest('hex') };
}

export function authenticateAuthority(key, envelope) {
  requireCondition(fields(envelope, ['body', 'mac']) && validHash(envelope.mac), 'AUTHORITY_INTEGRITY');
  const expected = signAuthority(key, envelope.body).mac;
  requireCondition(timingSafeEqual(Buffer.from(expected, 'hex'), Buffer.from(envelope.mac, 'hex')), 'AUTHORITY_INTEGRITY');
  return envelope.body;
}

export async function authorityKey(directory, filename = 'checkpoint-key.json') {
  const document = await strictJson(join(directory, filename));
  requireCondition(fields(document, ['key']) && validHash(document.key), 'AUTHORITY_KEY_INVALID');
  return Buffer.from(document.key, 'hex');
}

export async function readDeploymentAuthority(path) {
  requireCondition(resolve(path) === path && await realpath(dirname(path)) === dirname(path), 'AUTHORITY_PATH_INVALID');
  const info = await lstat(dirname(path));
  requireCondition(info.isDirectory() && info.uid === process.getuid() && (info.mode & 0o077) === 0,
    'AUTHORITY_PATH_INVALID');
  const body = authenticateAuthority(await authorityKey(dirname(path), 'cutover-key.json'), await strictJson(path));
  const phases = ['requested', 'drained', 'imported', 'authority_switched', 'complete'];
  requireCondition(body.format === 'officetown-outlook-cutover/1'
    && phases.indexOf(body.phase) >= 0 && body.revision === phases.indexOf(body.phase), 'AUTHORITY_PHASE_INVALID');
  return body;
}

// Hash exact retained files, streaming large databases without copying bytes.
// Lock files have no business bytes; authority markers are additive metadata.
export async function directoryManifest(directory) {
  const files = [];
  const names = (await readdir(directory)).filter(name => !['owner.lock', RETIRED, PENDING].includes(name)).sort();
  requireCondition(names.length <= 65536, 'MIGRATION_FILE_CAPACITY');
  for (const name of names) {
    const file = await open(join(directory, name), constants.O_RDONLY | constants.O_NOFOLLOW | constants.O_NONBLOCK);
    try {
      const before = await file.stat();
      requireCondition(before.isFile() && before.nlink === 1 && before.uid === process.getuid()
        && (before.mode & 0o077) === 0, 'MIGRATION_FILE_INVALID');
      const hash = createHash('sha256');
      const buffer = Buffer.alloc(1048576);
      let total = 0;
      while (true) {
        const { bytesRead } = await file.read(buffer, 0, buffer.length, null);
        if (bytesRead === 0) break;
        total += bytesRead; hash.update(buffer.subarray(0, bytesRead));
      }
      const after = await file.stat();
      requireCondition(total === before.size && after.size === before.size && after.mtimeMs === before.mtimeMs
        && after.ctimeMs === before.ctimeMs,
        'MIGRATION_SOURCE_CHANGED');
      files.push({ name, bytes: total, sha256: hash.digest('hex') });
    } finally { await file.close(); }
  }
  return { sha256: digest(files), files: files.length, bytes: files.reduce((sum, item) => sum + item.bytes, 0) };
}

export async function assertServiceAuthority(directory) {
  // Even malformed retirement metadata is a fence, not permission to fall back.
  try { await lstat(join(directory, RETIRED)); requireCondition(false, 'SOURCE_RETIRED'); }
  catch (error) { if (error.code !== 'ENOENT') throw error; }
  const pending = await strictJson(join(directory, PENDING));
  if (pending === null) return null;
  const gate = authenticateAuthority(await authorityKey(directory), pending);
  requireCondition(gate.status === 'ready' && gate.candidate_directory === directory, 'AUTHORITY_PENDING');
  const authority = await readDeploymentAuthority(gate.plan.authority_path);
  requireCondition(['authority_switched', 'complete'].includes(authority.phase)
    && authority.operation_id === gate.plan.migration_id
    && authority.source_directory === gate.plan.source_directory
    && authority.target_directory === gate.plan.target_directory
    && authority.configuration_hash === gate.plan.configuration_hash
    && authority.evidence?.report?.candidate_directory === directory
    && authority.evidence.report.candidate_gate_sha256 === digest(gate), 'AUTHORITY_PENDING');
  const source = authenticateAuthority(await authorityKey(gate.plan.source_directory),
    await strictJson(join(gate.plan.source_directory, RETIRED)));
  requireCondition(source.phase === 'retired' && digest(source.plan) === digest(gate.plan)
    && digest(source.report) === digest(authority.evidence.report), 'AUTHORITY_INTEGRITY');
  return gate;
}
