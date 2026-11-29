import assert from 'node:assert/strict';
import { createHmac } from 'node:crypto';
import { renameSync, writeFileSync } from 'node:fs';
import { lstat, mkdir, mkdtemp, readdir, readFile, rename, symlink, writeFile } from 'node:fs/promises';
import { join, resolve } from 'node:path';
import test from 'node:test';
import { createService } from './core.mjs';
import { createLabConfiguration } from './fixture.mjs';
import { canonical, digest } from './protocol.mjs';
import { publishInitialFiles, writePrivateJson } from './storage.mjs';

const evidence = process.env.OUTLOOK_SERVICE_EVIDENCE_DIRECTORY;
assert.ok(evidence, 'Fresh lab evidence is required.');
await mkdir(evidence, { recursive: true, mode: 0o700 });
const run = await mkdtemp(join(resolve(evidence), 'startup-tests-'));
const bounded = { timeout: 30000 };
const checkpointName = npc => 'mailbox-' + digest(npc + '-mailbox') + '.json';
const health = service => service.request({ id: 'health', method: 'health', params: {} });
async function contents(directory) {
  return Object.fromEntries(await Promise.all((await readdir(directory)).filter(name => name !== 'owner.lock')
    .map(async name => [name, await readFile(join(directory, name), 'utf8')])));
}
async function privateFixture(name) {
  const directory = join(run, name);
  await mkdir(directory, { mode: 0o700 });
  return directory;
}

test('configuration is detached synchronously and nested identity/grants remain private', bounded, async t => {
  const configuration = createLabConfiguration();
  const original = structuredClone(configuration);
  const stateDirectory = join(run, 'private-configuration');
  const starting = createService({ configuration, stateDirectory });
  configuration.world_id = 'immediate-mutated-world';
  configuration.mailboxes[0].npc_id = 'mutated-principal';
  configuration.mailboxes[0].configuration.contacts.grants[0] = 'Invalid.Grant';
  const service = await starting;
  t.after(() => service.close());
  configuration.mailboxes.length = 0;
  assert.equal((await health(service)).world_id, original.world_id);
  const tools = await service.request({ id: 'tools', method: 'list_tools', params: {
    mailbox_id: 'npc-a-mailbox', binding: { principal_id: 'npc-a', task_id: 'task', attempt_id: 'one' } } });
  assert.equal(tools.tools.length, 42);
  assert.deepEqual(JSON.parse(await readFile(join(stateDirectory, 'configuration.json'), 'utf8')).configuration, original);
  await service.close();
  const recovered = await createService({ configuration: original, stateDirectory });
  t.after(() => recovered.close());
  assert.equal((await health(recovered)).world_id, original.world_id);
});

test('configuration rejects executable descriptors and proxies without evaluating them', bounded, async () => {
  let executed = false;
  const configuration = createLabConfiguration();
  Object.defineProperty(configuration, 'world_id', { enumerable: true, get() { executed = true; throw Error('getter'); } });
  await assert.rejects(createService({ configuration, stateDirectory: join(run, 'getter') }), { code: 'INVALID_CONFIGURATION' });
  assert.equal(executed, false);
  const proxy = new Proxy({}, { ownKeys() { executed = true; throw Error('trap'); } });
  await assert.rejects(createService({ configuration: proxy, stateDirectory: join(run, 'proxy') }), { code: 'INVALID_CONFIGURATION' });
  assert.equal(executed, false);
});

test('invalid later owner leaves no configuration/key/checkpoints and lease is retryable', bounded, async t => {
  const configuration = createLabConfiguration();
  configuration.mailboxes[1].configuration.contacts.grants = ['Invalid.Grant'];
  const stateDirectory = join(run, 'invalid-later-owner');
  await assert.rejects(createService({ configuration, stateDirectory }));
  assert.deepEqual(await contents(stateDirectory), {});
  const recovered = await createService({ configuration: createLabConfiguration(), stateDirectory });
  t.after(() => recovered.close());
  assert.equal((await health(recovered)).mailboxes, 2);
});

test('invalid later checkpoint does not publish an earlier missing mailbox or rewrite existing bytes', bounded, async t => {
  const selected = { configuration: createLabConfiguration(), stateDirectory: join(run, 'later-checkpoint') };
  const service = await createService(selected);
  await service.close();
  await rename(join(selected.stateDirectory, checkpointName('npc-a')), join(selected.stateDirectory, 'original-a.json'));
  const later = join(selected.stateDirectory, checkpointName('npc-b'));
  const saved = JSON.parse(await readFile(later, 'utf8'));
  const original = structuredClone(saved);
  saved.document.durable.version = 'unknown-owner';
  const { key } = JSON.parse(await readFile(join(selected.stateDirectory, 'checkpoint-key.json'), 'utf8'));
  saved.mac = createHmac('sha256', Buffer.from(key, 'hex')).update(canonical(saved.document)).digest('hex');
  await writeFile(later, JSON.stringify(saved), { mode: 0o600 });
  const before = await contents(selected.stateDirectory);
  await assert.rejects(createService(selected), { code: 'CHECKPOINT_OWNER_VERSION_UNSUPPORTED' });
  assert.deepEqual(await contents(selected.stateDirectory), before);
  await writeFile(later, JSON.stringify(original), { mode: 0o600 });
  const recovered = await createService(selected);
  t.after(() => recovered.close());
  assert.equal((await health(recovered)).mailboxes, 2);
});

test('missing checkpoint key fails closed without regenerating or rewriting state', bounded, async () => {
  const selected = { configuration: createLabConfiguration(), stateDirectory: join(run, 'missing-key') };
  const service = await createService(selected);
  await service.close();
  await rename(join(selected.stateDirectory, 'checkpoint-key.json'), join(selected.stateDirectory, 'key-retained.json'));
  const before = await contents(selected.stateDirectory);
  await assert.rejects(createService(selected), { code: 'CHECKPOINT_KEY_MISSING' });
  assert.deepEqual(await contents(selected.stateDirectory), before);
});

test('failed runtime rename cleans only its own temporary file', bounded, async () => {
  const directory = await privateFixture('failed-runtime-write');
  await mkdir(join(directory, 'occupied.json'), { mode: 0o700 });
  await writeFile(join(directory, '.foreign-temp'), 'preserve', { mode: 0o600 });
  await assert.rejects(writePrivateJson(directory, 'occupied.json', { synthetic: true }));
  assert.deepEqual((await readdir(directory)).sort(), ['.foreign-temp', 'occupied.json']);
  assert.equal(await readFile(join(directory, '.foreign-temp'), 'utf8'), 'preserve');
});

test('bootstrap destination conflict rolls back only newly published files', bounded, async () => {
  const directory = await privateFixture('publication-conflict');
  await writeFile(join(directory, 'key.json'), 'preexisting', { mode: 0o600 });
  await assert.rejects(publishInitialFiles(directory, [
    { filename: 'configuration.json', data: { config: true } },
    { filename: 'key.json', data: { key: true } },
  ], () => {}), { code: 'EEXIST' });
  assert.deepEqual(await contents(directory), { 'key.json': 'preexisting' });
});

test('bootstrap never follows or replaces a preexisting symbolic destination', bounded, async () => {
  const directory = await privateFixture('publication-symlink');
  const target = join(directory, 'retained.json');
  await writeFile(target, 'preserve-target', { mode: 0o600 });
  await symlink(target, join(directory, 'key.json'));
  await assert.rejects(publishInitialFiles(directory, [
    { filename: 'configuration.json', data: { config: true } },
    { filename: 'key.json', data: { key: true } },
  ], () => {}), { code: 'EEXIST' });
  assert.equal((await lstat(join(directory, 'key.json'))).isSymbolicLink(), true);
  assert.equal(await readFile(target, 'utf8'), 'preserve-target');
  assert.deepEqual((await readdir(directory)).sort(), ['key.json', 'retained.json']);
});

test('existing-only bootstrap still checks the held lease before returning', bounded, async () => {
  const directory = await privateFixture('empty-publication');
  await assert.rejects(publishInitialFiles(directory, [], () => {
    throw Object.assign(Error('lost'), { code: 'OWNER_LEASE_LOST' });
  }), { code: 'OWNER_LEASE_LOST' });
  assert.deepEqual(await contents(directory), {});
});

test('lease loss after publication rolls back the file already linked', bounded, async () => {
  const directory = await privateFixture('post-publication-lease-loss');
  let checks = 0;
  await assert.rejects(publishInitialFiles(directory, [{ filename: 'new.json', data: { ok: true } }], () => {
    if (++checks === 2) throw Object.assign(Error('lost'), { code: 'OWNER_LEASE_LOST' });
  }), { code: 'OWNER_LEASE_LOST' });
  assert.deepEqual(await contents(directory), {});
});

test('uncertain rollback preserves foreign replacement and earlier dependency, reporting incomplete', bounded, async () => {
  const directory = await privateFixture('rollback-replacement');
  let checks = 0;
  await assert.rejects(publishInitialFiles(directory, [
    { filename: 'configuration.json', data: { keep: 'dependency' } },
    { filename: 'checkpoint.json', data: { own: true } },
  ], () => {
    if (++checks !== 4) return;
    renameSync(join(directory, 'checkpoint.json'), join(directory, 'original-retained.json'));
    writeFileSync(join(directory, 'checkpoint.json'), 'foreign', { mode: 0o600 });
    throw Error('lease lost after foreign replacement');
  }), { code: 'STARTUP_ROLLBACK_INCOMPLETE' });
  assert.deepEqual(await contents(directory), {
    'configuration.json': '{"keep":"dependency"}', 'checkpoint.json': 'foreign', 'original-retained.json': '{"own":true}',
  });
});
