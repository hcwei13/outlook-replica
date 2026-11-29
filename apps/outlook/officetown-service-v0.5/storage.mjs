import { createHash, createHmac, timingSafeEqual } from 'node:crypto';
import { constants } from 'node:fs';
import { open } from 'node:fs/promises';
import { join } from 'node:path';
import { promisify } from 'node:util';
import { gzip, gunzip } from 'node:zlib';
import { LIMITS, canonical, digest, fields, requireCondition } from '../officetown-service-v0.4/protocol.mjs';
import { publishInitialFiles, readPrivateJson, writePrivateJson } from '../officetown-service-v0.4/storage.mjs';

export { privateDirectory, privateSocket, publishInitialFiles, readPrivateJson, writePrivateJson }
  from '../officetown-service-v0.4/storage.mjs';

export const STORAGE_FORMAT = 'officetown-outlook-compressed-generations/1';
const compress = promisify(gzip);
const decompress = promisify(gunzip);
const hash = bytes => createHash('sha256').update(bytes).digest('hex');
const validHash = value => typeof value === 'string' && /^[a-f0-9]{64}$/.test(value);
const MAX_GENERATIONS = LIMITS.operationsPerMailbox + 4096 + 1;

function verify(condition) { requireCondition(condition, 'STORAGE_INTEGRITY'); }

export async function bindConfiguration(directory, configuration) {
  const hashValue = digest(configuration);
  const existing = await readPrivateJson(join(directory, 'configuration.json'));
  const legacy = existing !== null && fields(existing, ['hash', 'configuration']);
  const current = existing !== null && fields(existing, ['hash', 'configuration', 'storage_format'])
    && existing.storage_format === STORAGE_FORMAT;
  requireCondition(existing === null || ((legacy || current) && existing.hash === hashValue
    && digest(existing.configuration) === hashValue), 'CONFIGURATION_CONFLICT');
  return { hash: hashValue, missing: existing === null, legacy };
}

export async function legacyConfigurationArchive(directory) {
  const file = await open(join(directory, 'configuration.json'), constants.O_RDONLY | constants.O_NOFOLLOW | constants.O_NONBLOCK);
  try {
    const info = await file.stat();
    verify(info.isFile() && info.uid === process.getuid() && (info.mode & 0o077) === 0
      && info.size <= LIMITS.checkpointBytes);
    const bytes = await file.readFile();
    return { source: 'configuration.json', encoding: 'base64', bytes: bytes.length,
      sha256: hash(bytes), data: bytes.toString('base64') };
  } finally { await file.close(); }
}

async function encode(value) {
  const bytes = Buffer.from(JSON.stringify(value));
  requireCondition(bytes.length <= LIMITS.checkpointBytes, 'CHECKPOINT_CAPACITY');
  const packed = await compress(bytes, { level: 6 });
  return { encoding: 'gzip+base64', bytes: bytes.length, sha256: hash(bytes), data: packed.toString('base64') };
}

async function decode(payload) {
  verify(fields(payload, ['encoding', 'bytes', 'sha256', 'data']) && payload.encoding === 'gzip+base64'
    && Number.isSafeInteger(payload.bytes) && payload.bytes > 0 && payload.bytes <= LIMITS.checkpointBytes
    && validHash(payload.sha256) && typeof payload.data === 'string'
    && payload.data.length <= LIMITS.checkpointBytes);
  const packed = Buffer.from(payload.data, 'base64');
  verify(packed.toString('base64') === payload.data);
  const bytes = await decompress(packed, { maxOutputLength: payload.bytes });
  verify(bytes.length === payload.bytes && hash(bytes) === payload.sha256);
  return JSON.parse(new TextDecoder('utf-8', { fatal: true }).decode(bytes));
}

// The active envelope is an atomic self-contained generation selector. Archives
// retain only appended events/receipts and headers, not quadratic full snapshots.
export function createCheckpointStorage({ directory, key, assertHeld }) {
  const states = new Map();
  function sign(body) {
    return { body, mac: createHmac('sha256', key).update(canonical(body)).digest('hex') };
  }
  function authenticated(value) {
    verify(fields(value, ['body', 'mac']) && validHash(value.mac));
    const expected = sign(value.body).mac;
    verify(timingSafeEqual(Buffer.from(expected, 'hex'), Buffer.from(value.mac, 'hex')));
    return value.body;
  }
  function archiveName(filename, sha256) {
    verify(/^mailbox-[a-f0-9]{64}\.json$/.test(filename) && validHash(sha256));
    return filename + '.archive-' + sha256 + '.json';
  }
  function checkpointParts(value) {
    verify(fields(value, ['document', 'mac']) && Array.isArray(value.document?.durable?.journal)
      && Array.isArray(value.document.operations));
    return { events: value.document.durable.journal, operations: value.document.operations };
  }
  async function restore(filename, legacy, active) {
    if (active === null) return legacy;
    verify(legacy !== null);
    const head = authenticated(active);
    verify(fields(head, ['format', 'filename', 'generation', 'archive', 'checkpoint'])
      && head.format === STORAGE_FORMAT && head.filename === filename
      && Number.isSafeInteger(head.generation) && head.generation >= 0 && head.generation < MAX_GENERATIONS
      && validHash(head.archive));
    const checkpoint = await decode(head.checkpoint);
    const archives = [];
    let pointer = head.archive;
    let archiveBytes = 0;
    for (let generation = head.generation; generation >= 0; generation -= 1) {
      assertHeld();
      const envelope = await readPrivateJson(join(directory, archiveName(filename, pointer)));
      verify(envelope !== null && digest(envelope) === pointer);
      archiveBytes += Buffer.byteLength(JSON.stringify(envelope));
      const body = authenticated(envelope);
      verify(fields(body, ['format', 'filename', 'generation', 'previous', 'before', 'after', 'delta'])
        && body.format === STORAGE_FORMAT && body.filename === filename && body.generation === generation
        && validHash(body.after) && (generation === 0 ? body.previous === null && body.before === null
          : validHash(body.previous) && validHash(body.before)));
      archives.push({ body, delta: await decode(body.delta) });
      pointer = body.previous;
    }
    let reconstructed = null;
    for (const { body, delta } of archives.reverse()) {
      verify(fields(delta, ['template', 'event_start', 'operation_start', 'events', 'operations'])
        && Array.isArray(delta.events) && Array.isArray(delta.operations));
      const prior = reconstructed === null ? { events: [], operations: [] } : checkpointParts(reconstructed);
      verify((reconstructed === null ? body.before === null : body.before === digest(reconstructed))
        && delta.event_start === prior.events.length && delta.operation_start === prior.operations.length);
      const next = delta.template;
      const empty = checkpointParts(next);
      verify(empty.events.length === 0 && empty.operations.length === 0);
      next.document.durable.journal = [...prior.events, ...delta.events];
      next.document.operations = [...prior.operations, ...delta.operations];
      verify(digest(next) === body.after);
      if (body.generation === 0) verify(digest(next) === digest(legacy));
      reconstructed = next;
    }
    verify(digest(reconstructed) === digest(checkpoint));
    states.set(filename, { checkpoint, head, activeBytes: Buffer.byteLength(JSON.stringify(active)), archiveBytes });
    return checkpoint;
  }
  async function prepare(filename, checkpoint) {
    const previous = states.get(filename);
    if (previous && digest(previous.checkpoint) === digest(checkpoint)) return null;
    const prior = previous ? checkpointParts(previous.checkpoint) : { events: [], operations: [] };
    const next = checkpointParts(checkpoint);
    verify(next.events.length >= prior.events.length && next.operations.length >= prior.operations.length
      && canonical(next.events.slice(0, prior.events.length)) === canonical(prior.events)
      && canonical(next.operations.slice(0, prior.operations.length)) === canonical(prior.operations));
    const generation = previous ? previous.head.generation + 1 : 0;
    requireCondition(generation < MAX_GENERATIONS, 'CHECKPOINT_CAPACITY');
    const template = structuredClone(checkpoint);
    template.document.durable.journal = [];
    template.document.operations = [];
    const delta = await encode({ template, event_start: prior.events.length, operation_start: prior.operations.length,
      events: next.events.slice(prior.events.length), operations: next.operations.slice(prior.operations.length) });
    const archive = sign({ format: STORAGE_FORMAT, filename, generation, previous: previous?.head.archive ?? null,
      before: previous ? digest(previous.checkpoint) : null, after: digest(checkpoint), delta });
    const archiveHash = digest(archive);
    const head = { format: STORAGE_FORMAT, filename, generation, archive: archiveHash, checkpoint: await encode(checkpoint) };
    const active = sign(head);
    const activeBytes = Buffer.byteLength(JSON.stringify(active));
    requireCondition(activeBytes <= LIMITS.checkpointBytes, 'CHECKPOINT_CAPACITY');
    return { files: [{ filename: archiveName(filename, archiveHash), data: archive },
      { filename: filename + '.v5.json', data: active }], state: { checkpoint: structuredClone(checkpoint), head, activeBytes,
      archiveBytes: (previous?.archiveBytes ?? 0) + Buffer.byteLength(JSON.stringify(archive)) } };
  }
  function accept(filename, prepared) {
    if (prepared) states.set(filename, prepared.state);
  }
  async function persist(filename, checkpoint) {
    const prepared = await prepare(filename, checkpoint);
    if (prepared) {
      const [archive, active] = prepared.files;
      // An unreferenced content-addressed archive can survive an interrupted
      // publication. Reuse only identical authenticated bytes, never overwrite.
      const existing = await readPrivateJson(join(directory, archive.filename));
      if (existing === null) await publishInitialFiles(directory, [archive], assertHeld);
      else verify(canonical(existing) === canonical(archive.data));
      assertHeld();
      await writePrivateJson(directory, active.filename, active.data);
      assertHeld();
      accept(filename, prepared);
    }
    return states.get(filename).activeBytes;
  }
  function capacity(filename) {
    const current = states.get(filename);
    return { format: STORAGE_FORMAT, generation: current.head.generation,
      logical_checkpoint_bytes: current.head.checkpoint.bytes, active_checkpoint_bytes: current.activeBytes,
      retained_archive_bytes: current.archiveBytes, retained_archives: current.head.generation + 1,
      owner_lifetime_extended: false, receipt_eviction: false };
  }
  return { restore, prepare, accept, persist, capacity };
}
