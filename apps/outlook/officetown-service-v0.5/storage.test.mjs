import assert from 'node:assert/strict';
import { createHash, createHmac } from 'node:crypto';
import { spawn } from 'node:child_process';
import { once } from 'node:events';
import { mkdir, mkdtemp, readFile, readdir, rename, rmdir, writeFile } from 'node:fs/promises';
import { createConnection } from 'node:net';
import { join, resolve } from 'node:path';
import test from 'node:test';
import { fileURLToPath } from 'node:url';
import { gunzipSync } from 'node:zlib';
import { createService } from './core.mjs';
import { createService as createV4 } from '../officetown-service-v0.4/core.mjs';
import { createService as createV3 } from '../officetown-service-v0.3/core.mjs';
import { createService as createV2 } from '../officetown-service-v0.2/core.mjs';
import { createLabConfiguration } from './fixture.mjs';
import { canonical, digest } from './protocol.mjs';
import { STORAGE_FORMAT, createCheckpointStorage, publishInitialFiles, readPrivateJson } from './storage.mjs';

const evidence = process.env.OUTLOOK_SERVICE_EVIDENCE_DIRECTORY;
assert.ok(evidence, 'Set a fresh lab-owned OUTLOOK_SERVICE_EVIDENCE_DIRECTORY.');
await mkdir(evidence, { recursive: true, mode: 0o700 });
const run = await mkdtemp(join(resolve(evidence), 'compressed-storage-tests-'));
const mailbox_id = 'npc-a-mailbox';
const binding = { principal_id: 'npc-a', task_id: 'storage-task', attempt_id: 'storage-attempt' };
const filename = 'mailbox-' + digest(mailbox_id) + '.json';
let sequence = 0;
const request = (service, method, params) => service.request({ id: String(++sequence), method, params });
const call = (service, name, args, operation_id) => request(service, 'call_tool', {
  mailbox_id, binding, name, arguments: args, operation_id,
});
const state = service => request(service, 'read_state', { mailbox_id });
const capacity = service => request(service, 'capacity', { mailbox_id });
const json = value => ({ body: { content_type: 'application/json', text: JSON.stringify(value) } });
const message = content => ({ subject: 'Synthetic compressed state', body: { contentType: 'text', content },
  toRecipients: [{ emailAddress: { address: 'npc-b@lab.invalid' } }], ccRecipients: [], replyTo: [], isRead: false });
const file = (selected, suffix = '') => join(selected.stateDirectory, filename + suffix);
const load = path => readPrivateJson(path);
const save = (path, value) => writeFile(path, JSON.stringify(value), { mode: 0o600 });
async function setup(name, factory = createService) {
  const selected = { configuration: createLabConfiguration(), stateDirectory: join(run, name) };
  return { ...selected, service: await factory(selected) };
}
async function manifest(directory) {
  const entries = await readdir(directory, { withFileTypes: true });
  const result = {};
  for (const entry of entries.sort((a, b) => a.name.localeCompare(b.name))) {
    if (!entry.isFile() || entry.name === 'owner.lock') continue;
    result[entry.name] = createHash('sha256').update(await readFile(join(directory, entry.name))).digest('hex');
  }
  return result;
}
async function resign(selected, envelope) {
  const { key } = await load(join(selected.stateDirectory, 'checkpoint-key.json'));
  envelope.mac = createHmac('sha256', Buffer.from(key, 'hex')).update(canonical(envelope.body)).digest('hex');
}

test('fresh compressed storage retains deployment anchors and reports unchanged native lifetime limits', { timeout: 30000 }, async t => {
  const selected = await setup('fresh');
  t.after(() => selected.service.close());
  const config = await load(join(selected.stateDirectory, 'configuration.json'));
  assert.equal(config.storage_format, STORAGE_FORMAT);
  assert.ok(await load(join(selected.stateDirectory, 'checkpoint-key.json')));
  assert.equal((await load(file(selected))).document.durable.version, 'outlook-officetown-owner-0.3');
  const active = await load(file(selected, '.v5.json'));
  assert.equal(active.body.checkpoint.encoding, 'gzip+base64');
  const stats = await capacity(selected.service);
  assert.equal(stats.owner_version, 'outlook-officetown-owner-0.3');
  assert.equal(stats.operation_receipts.limit, 10000);
  assert.equal(stats.storage.generation, 0);
  assert.equal(stats.storage.owner_lifetime_extended, false);
  assert.equal(stats.storage.receipt_eviction, false);
  assert.equal(stats.storage.retained_archives, 1);
  assert.deepEqual((await request(selected.service, 'health', {})).fenced_mailboxes, 0);
});

test('compressed writes and signed receipt replay survive restart without cached-replay archive growth', { timeout: 30000 }, async t => {
  const selected = await setup('restart');
  t.after(() => selected.service.close());
  const anchor = await readFile(file(selected));
  const args = json(message('Repeated realistic local payload. 第二行\n'.repeat(100)));
  const accepted = await call(selected.service, 'outlook_mail_create_draft', args, 'draft-1');
  await assert.rejects(call(selected.service, 'outlook_tool_missing', {}, 'rejection-1'), { code: 'NATIVE_REJECTED' });
  const before = await state(selected.service);
  const stats = await capacity(selected.service);
  assert.ok(stats.storage.active_checkpoint_bytes < stats.storage.logical_checkpoint_bytes / 2);
  assert.ok(stats.storage.generation >= 2);
  const beforeFiles = await manifest(selected.stateDirectory);
  await selected.service.close();
  const recovered = await createService(selected);
  t.after(() => recovered.close());
  assert.deepEqual(await state(recovered), before);
  assert.deepEqual(await call(recovered, 'outlook_mail_create_draft', args, 'draft-1'), accepted);
  await assert.rejects(call(recovered, 'outlook_tool_missing', {}, 'rejection-1'), { code: 'NATIVE_REJECTED' });
  await assert.rejects(call(recovered, 'outlook_mail_create_draft', json(message('different')), 'draft-1'), { code: 'OPERATION_CONFLICT' });
  assert.deepEqual(await manifest(selected.stateDirectory), beforeFiles);
  assert.deepEqual(await readFile(file(selected)), anchor);
  assert.equal((await capacity(recovered)).storage.retained_archives, stats.storage.retained_archives);
});

for (const [label, factory, version] of [
  ['v4', createV4, 'outlook-officetown-owner-0.3'],
  ['v3', createV3, 'outlook-officetown-owner-0.2'],
  ['v2', createV2, 'outlook-officetown-owner-0.1'],
]) {
  test(label + ' migration preserves exact source bytes, owner version, state and receipts; predecessor fenced', { timeout: 30000 }, async t => {
    const selected = await setup('migrate-' + label, factory);
    t.after(() => selected.service.close());
    const args = json(message('Original legacy body. 原件'));
    const accepted = await call(selected.service, 'outlook_mail_create_draft', args, 'legacy-1');
    await assert.rejects(call(selected.service, 'outlook_tool_missing', {}, 'legacy-refusal'), { code: 'NATIVE_REJECTED' });
    const before = await state(selected.service);
    const originalConfig = await readFile(join(selected.stateDirectory, 'configuration.json'));
    const originalCheckpoint = await readFile(file(selected));
    await selected.service.close();
    const migrated = await createService(selected);
    t.after(() => migrated.close());
    assert.deepEqual(await state(migrated), before);
    assert.deepEqual(await call(migrated, 'outlook_mail_create_draft', args, 'legacy-1'), accepted);
    await assert.rejects(call(migrated, 'outlook_tool_missing', {}, 'legacy-refusal'), { code: 'NATIVE_REJECTED' });
    assert.equal((await capacity(migrated)).owner_version, version);
    assert.deepEqual(await readFile(file(selected)), originalCheckpoint);
    const archive = await load(join(selected.stateDirectory, 'configuration-v4-original.json'));
    assert.deepEqual(Buffer.from(archive.data, 'base64'), originalConfig);
    assert.equal(archive.bytes, originalConfig.length);
    assert.equal(archive.sha256, createHash('sha256').update(originalConfig).digest('hex'));
    await call(migrated, 'outlook_mail_create_draft', json(message('After migration')), 'v5-new');
    const after = await state(migrated);
    await migrated.close();
    await assert.rejects(createV4(selected), { code: 'CONFIGURATION_CONFLICT' });
    const restarted = await createService(selected);
    t.after(() => restarted.close());
    assert.deepEqual(await state(restarted), after);
    assert.deepEqual(await readFile(file(selected)), originalCheckpoint);
  });
}

for (const scenario of ['head-mac', 'head-namespace', 'head-generation', 'missing-archive', 'archive-tamper', 'missing-active', 'missing-anchor', 'gzip-length', 'gzip-hash', 'gzip-base64']) {
  test(scenario + ' fails closed without startup writes and releases its lease', { timeout: 30000 }, async t => {
    const selected = await setup('corrupt-' + scenario);
    t.after(() => selected.service.close());
    await selected.service.close();
    const activePath = file(selected, '.v5.json');
    const head = await load(activePath);
    const archivePath = file(selected, '.archive-' + head.body.archive + '.json');
    let target = activePath;
    if (scenario === 'missing-archive' || scenario === 'archive-tamper') target = archivePath;
    if (scenario === 'missing-anchor') target = file(selected);
    const original = await readFile(target);
    const missing = scenario.startsWith('missing-');
    if (missing) await rename(target, target + '.held');
    else if (scenario === 'archive-tamper') {
      const archive = await load(archivePath);
      archive.body.generation += 1;
      await save(archivePath, archive);
    } else {
      if (scenario === 'head-mac') head.mac = '0'.repeat(64);
      if (scenario === 'head-namespace') head.body.filename = 'mailbox-' + 'f'.repeat(64) + '.json';
      if (scenario === 'head-generation') head.body.generation = 10000 + 4096 + 1;
      if (scenario === 'gzip-length') head.body.checkpoint.bytes = 1;
      if (scenario === 'gzip-hash') head.body.checkpoint.sha256 = 'f'.repeat(64);
      if (scenario === 'gzip-base64') head.body.checkpoint.data += '!';
      if (scenario !== 'head-mac') await resign(selected, head);
      await save(activePath, head);
    }
    const before = await manifest(selected.stateDirectory);
    await assert.rejects(createService(selected));
    assert.deepEqual(await manifest(selected.stateDirectory), before);
    if (missing) await rename(target + '.held', target);
    else await writeFile(target, original, { mode: 0o600 });
    const recovered = await createService(selected);
    t.after(() => recovered.close());
    assert.equal((await request(recovered, 'health', {})).fenced_mailboxes, 0);
  });
}

test('all existing native candidates authenticate before the first migration file is published', { timeout: 30000 }, async t => {
  const selected = await setup('all-candidate-admission', createV4);
  t.after(() => selected.service.close());
  await selected.service.close();
  const secondPath = join(selected.stateDirectory, 'mailbox-' + digest('npc-b-mailbox') + '.json');
  const second = await load(secondPath);
  second.mac = '0'.repeat(64);
  await save(secondPath, second);
  const before = await manifest(selected.stateDirectory);
  await assert.rejects(createService(selected), { code: 'CHECKPOINT_INTEGRITY' });
  assert.deepEqual(await manifest(selected.stateDirectory), before);
  assert.ok(!(await readdir(selected.stateDirectory)).some(name => name.endsWith('.v5.json')));
});

test('legacy migration refuses a missing source mailbox instead of reseeding it', { timeout: 30000 }, async t => {
  const selected = await setup('missing-legacy-source', createV4);
  t.after(() => selected.service.close());
  await selected.service.close();
  await rename(file(selected), file(selected, '.held'));
  const before = await manifest(selected.stateDirectory);
  await assert.rejects(createService(selected), { code: 'CHECKPOINT_MISSING' });
  assert.deepEqual(await manifest(selected.stateDirectory), before);
  await rename(file(selected, '.held'), file(selected));
  const recovered = await createService(selected);
  t.after(() => recovered.close());
  assert.equal((await request(recovered, 'health', {})).fenced_mailboxes, 0);
});

test('a prepublished migration generation resumes only after source/configuration validation', { timeout: 30000 }, async t => {
  const selected = await setup('migration-resume', createV4);
  t.after(() => selected.service.close());
  await selected.service.close();
  const { key } = await load(join(selected.stateDirectory, 'checkpoint-key.json'));
  const storage = createCheckpointStorage({ directory: selected.stateDirectory, key: Buffer.from(key, 'hex'), assertHeld() {} });
  const prepared = await storage.prepare(filename, await load(file(selected)));
  await publishInitialFiles(selected.stateDirectory, prepared.files, () => {});
  assert.equal((await load(join(selected.stateDirectory, 'configuration.json'))).storage_format, undefined);
  const recovered = await createService(selected);
  t.after(() => recovered.close());
  assert.equal((await capacity(recovered)).storage.generation, 0);
  assert.equal((await load(join(selected.stateDirectory, 'configuration.json'))).storage_format, STORAGE_FORMAT);
});

test('persist failure fences after effects and recovery reuses an identical orphan archive', { timeout: 30000 }, async t => {
  const selected = await setup('persistence-fence');
  t.after(() => selected.service.close());
  const active = file(selected, '.v5.json');
  await rename(active, active + '.held');
  await mkdir(active, { mode: 0o700 });
  const args = json(message('Uncertain write recovery fixture'));
  await assert.rejects(call(selected.service, 'outlook_mail_create_draft', args, 'uncertain-1'), { code: 'PERSISTENCE_UNKNOWN' });
  await assert.rejects(state(selected.service), { code: 'OWNER_FENCED' });
  await assert.rejects(call(selected.service, 'outlook_mail_create_draft', args, 'uncertain-1'), { code: 'OWNER_FENCED' });
  assert.equal((await request(selected.service, 'health', {})).fenced_mailboxes, 1);
  await selected.service.close();
  // Remove only the empty obstruction directory deliberately created above.
  await rmdir(active);
  await rename(active + '.held', active);
  const orphanNames = (await readdir(selected.stateDirectory)).filter(name => name.includes('.archive-'));
  const recovered = await createService(selected);
  t.after(() => recovered.close());
  const accepted = await call(recovered, 'outlook_mail_create_draft', args, 'uncertain-1');
  assert.equal(accepted.result.structuredContent.status, 201);
  assert.deepEqual((await readdir(selected.stateDirectory)).filter(name => name.includes('.archive-')), orphanNames);
  const before = await state(recovered);
  await recovered.close();
  const twice = await createService(selected);
  t.after(() => twice.close());
  assert.deepEqual(await state(twice), before);
  assert.deepEqual(await call(twice, 'outlook_mail_create_draft', args, 'uncertain-1'), accepted);
});

test('storage rejects altered event or receipt prefixes instead of evicting replay history', { timeout: 30000 }, async t => {
  const selected = await setup('immutable-prefix');
  t.after(() => selected.service.close());
  await selected.service.close();
  const checkpoint = await load(file(selected));
  const { key } = await load(join(selected.stateDirectory, 'checkpoint-key.json'));
  const storage = createCheckpointStorage({ directory: selected.stateDirectory, key: Buffer.from(key, 'hex'), assertHeld() {} });
  await storage.restore(filename, checkpoint, await load(file(selected, '.v5.json')));
  const next = structuredClone(checkpoint);
  next.document.operations.push(['fixture-receipt', { digest: 'a'.repeat(64), result: { accepted: true } }]);
  const prepared = await storage.prepare(filename, next);
  storage.accept(filename, prepared);
  next.document.operations[0][1].result.accepted = false;
  await assert.rejects(storage.prepare(filename, next), { code: 'STORAGE_INTEGRITY' });
  await assert.rejects(storage.prepare(filename, checkpoint), { code: 'STORAGE_INTEGRITY' });
  const eventNext = structuredClone(prepared.state.checkpoint);
  eventNext.document.durable.journal.push({ event: { kind: 'fixture' }, payload: 'original' });
  storage.accept(filename, await storage.prepare(filename, eventNext));
  eventNext.document.durable.journal.at(-1).payload = 'changed';
  await assert.rejects(storage.prepare(filename, eventNext), { code: 'STORAGE_INTEGRITY' });
});

test('36 automatic generations, six restarts and retained deltas preserve all state and operation receipts', { timeout: 30000 }, async t => {
  const selected = await setup('bounded-restarts');
  let service = selected.service;
  t.after(() => service.close());
  const receipts = [];
  const raw = await readFile(file(selected));
  const checkpoints = [];
  for (let cycle = 0; cycle < 6; cycle += 1) {
    for (let item = 0; item < 6; item += 1) {
      const id = 'cycle-' + cycle + '-item-' + item;
      const args = json(message(id + ' local synthetic body '.repeat(40)));
      const result = await call(service, 'outlook_mail_create_draft', args, id);
      receipts.push({ id, args, result });
    }
    const before = await state(service);
    const stats = await capacity(service);
    checkpoints.push(stats.storage);
    await service.close();
    service = await createService(selected);
    assert.deepEqual(await state(service), before);
    for (const receipt of receipts) {
      assert.deepEqual(await call(service, 'outlook_mail_create_draft', receipt.args, receipt.id), receipt.result);
    }
    assert.equal((await capacity(service)).storage.generation, stats.storage.generation);
  }
  assert.equal((await capacity(service)).operation_receipts.used, 36);
  assert.deepEqual(await readFile(file(selected)), raw);
  const archives = (await readdir(selected.stateDirectory)).filter(name => name.startsWith(filename + '.archive-'));
  let retainedOperations = 0;
  let retainedEvents = 0;
  let repeatedPriorEvents = 0;
  for (const name of archives) {
    const archived = await load(join(selected.stateDirectory, name));
    const delta = JSON.parse(gunzipSync(Buffer.from(archived.body.delta.data, 'base64')));
    retainedOperations += delta.operations.length;
    retainedEvents += delta.events.length;
    repeatedPriorEvents += delta.template.document.durable.journal.length;
    assert.equal(delta.template.document.operations.length, 0);
  }
  assert.equal(retainedOperations, 36);
  assert.equal(repeatedPriorEvents, 0);
  assert.ok(retainedEvents >= 36);
  const stats = (await capacity(service)).storage;
  assert.equal(stats.retained_archives, archives.length);
  assert.equal(stats.generation, 36);
  await save(join(selected.stateDirectory, 'bounded-restart-evidence.json'), {
    scope: 'synthetic-local-accelerated-not-production', operations: 36, restarts: 6,
    retained_events: retainedEvents, retained_operations: retainedOperations, checkpoints,
  });
});

async function launch(configurationPath, stateDirectory, socketPath, t) {
  const child = spawn(process.execPath, [fileURLToPath(new URL('./main.mjs', import.meta.url)),
    configurationPath, stateDirectory, socketPath], { stdio: ['ignore', 'pipe', 'pipe'] });
  let stopped = false;
  async function stop() {
    if (stopped) return;
    stopped = true;
    if (child.exitCode !== null || child.signalCode !== null) return;
    const finished = once(child, 'exit');
    child.kill('SIGTERM');
    const timer = setTimeout(() => child.kill('SIGKILL'), 3000);
    try { await finished; } finally { clearTimeout(timer); }
  }
  t.after(stop);
  const ready = await new Promise((resolveReady, reject) => {
    let stdout = '';
    let stderr = '';
    const timer = setTimeout(() => reject(new Error('Fixture child readiness timed out')), 5000);
    child.stderr.on('data', chunk => { stderr += chunk; });
    child.once('error', reject);
    child.once('exit', () => { clearTimeout(timer); reject(new Error('Fixture child stopped before ready: ' + stderr)); });
    child.stdout.on('data', chunk => {
      stdout += chunk;
      if (stdout.includes('\n')) {
        clearTimeout(timer);
        try { resolveReady(JSON.parse(stdout.split('\n')[0])); } catch (error) { reject(error); }
      }
    });
  });
  assert.equal(ready.ready, true);
  return { epoch: ready.owner_epoch, stop };
}

async function ipc(socketPath, method, params) {
  return new Promise((resolveResponse, reject) => {
    const socket = createConnection(socketPath);
    let response = '';
    socket.setTimeout(5000, () => { socket.destroy(); reject(new Error('Fixture IPC timed out')); });
    socket.once('error', reject);
    socket.once('connect', () => socket.write(JSON.stringify({ id: String(++sequence), method, params }) + '\n'));
    socket.on('data', bytes => { response += bytes; });
    socket.once('end', () => {
      try { resolveResponse(JSON.parse(response)); } catch (error) { reject(error); }
    });
  });
}

test('v0.5 CLI uses the existing Unix IPC and replays receipts across process restart with new epoch', { timeout: 30000 }, async t => {
  const directory = await mkdtemp(join(run, 'cli-'));
  const socketDirectory = await mkdtemp('/tmp/officetown-scaling-lab-storage-ipc-');
  const socketPath = join(socketDirectory, 'owner.sock');
  const configurationPath = join(directory, 'private-configuration.json');
  const stateDirectory = join(directory, 'state');
  await save(configurationPath, createLabConfiguration());
  const first = await launch(configurationPath, stateDirectory, socketPath, t);
  const params = { mailbox_id, binding, name: 'outlook_mail_create_draft',
    arguments: json(message('Process restart synthetic test')), operation_id: 'cli-operation' };
  const accepted = await ipc(socketPath, 'call_tool', { ...params, expected_owner_epoch: first.epoch });
  assert.equal(accepted.result.result.structuredContent.status, 201);
  const before = await ipc(socketPath, 'read_state', { mailbox_id });
  await first.stop();
  const second = await launch(configurationPath, stateDirectory, socketPath, t);
  assert.notEqual(second.epoch, first.epoch);
  const stale = await ipc(socketPath, 'call_tool', { ...params, expected_owner_epoch: first.epoch });
  assert.equal(stale.error.code, 'OWNER_EPOCH_MISMATCH');
  const replayed = await ipc(socketPath, 'call_tool', { ...params, expected_owner_epoch: second.epoch });
  assert.deepEqual(replayed.result, accepted.result);
  assert.deepEqual((await ipc(socketPath, 'read_state', { mailbox_id })).result, before.result);
  await second.stop();
});
