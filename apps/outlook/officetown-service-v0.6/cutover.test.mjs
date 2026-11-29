import assert from 'node:assert/strict';
import { randomBytes } from 'node:crypto';
import { mkdir, mkdtemp, readdir, readFile, writeFile, rename } from 'node:fs/promises';
import { join, resolve } from 'node:path';
import test from 'node:test';
import { createService } from './core.mjs';
import { createLabConfiguration } from './fixture.mjs';
import { importLegacyCandidate, prepareLegacyCutover } from './migration.mjs';
import { digest } from './protocol.mjs';
import { directoryManifest, signAuthority, RETIRED, PENDING } from '../officetown-service-v0.4/authority.mjs';

const evidence = process.env.OUTLOOK_SERVICE_EVIDENCE_DIRECTORY;
assert.ok(evidence, 'A fresh lab-owned evidence directory is required.');
await mkdir(evidence, { recursive: true, mode: 0o700 });
const run = await mkdtemp(join(resolve(evidence), 'cutover-tests-'));
let sequence = 0;
const mailbox_id = 'npc-a-mailbox';
const binding = { principal_id: 'npc-a', task_id: 'cutover-task', attempt_id: 'cutover-attempt' };
const call = (service, operation_id, subject = operation_id) => service.request({ id: String(++sequence), method: 'call_tool',
  params: { mailbox_id, binding, name: 'outlook_mail_create_draft', operation_id,
    arguments: { body: { content_type: 'application/json', text: JSON.stringify({ subject,
      body: { contentType: 'text', content: 'durable cutover 原字节' },
      toRecipients: [{ emailAddress: { address: 'npc-b@lab.invalid' } }], ccRecipients: [], replyTo: [], isRead: false }) } } } });
async function fixture(t, name, version = '0.5') {
  const root = join(run, name); await mkdir(root, { mode: 0o700 });
  const deployment = join(root, 'deployment'); await mkdir(deployment, { mode: 0o700 });
  const key = randomBytes(32);
  const configuration = createLabConfiguration();
  const selected = { configuration, sourceDirectory: join(root, 'source'), targetDirectory: join(root, 'successor'),
    migrationId: 'migrate-' + name, authorityPath: join(deployment, 'storage-cutover.json') };
  const body = { format: 'officetown-outlook-cutover/1', operation_id: selected.migrationId,
    source_directory: selected.sourceDirectory, target_directory: selected.targetDirectory,
    configuration_hash: digest(configuration), source_anchor_sha256: '1'.repeat(64),
    phase: 'drained', revision: 1, previous_sha256: '2'.repeat(64), evidence: {} };
  await writeFile(join(deployment, 'cutover-key.json'), JSON.stringify({ key: key.toString('hex') }), { mode: 0o600 });
  const writeAuthority = async (phase, report, mutate = {}) => {
    body.phase = phase; body.revision = ['requested', 'drained', 'imported', 'authority_switched', 'complete'].indexOf(phase);
    if (report) body.evidence = { report };
    await writeFile(selected.authorityPath, JSON.stringify(signAuthority(key, { ...body, ...mutate })), { mode: 0o600 });
  };
  await writeAuthority('drained');
  const { createService: legacyService } = await import('../officetown-service-v' + version + '/core.mjs');
  const old = await legacyService({ configuration, stateDirectory: selected.sourceDirectory });
  t.after(() => old.close());
  return { selected, old, writeAuthority, legacyService };
}

for (const version of ['0.4', '0.5']) test('v' + version + ' controlled cutover gates both writers, preserves receipts and new effects', async t => {
  const { selected, old, writeAuthority } = await fixture(t, 'positive-' + version, version);
  const before = await call(old, 'before');
  await assert.rejects(prepareLegacyCutover(selected), { code: 'OWNER_ALREADY_RUNNING' });
  assert.ok(!(await readdir(selected.sourceDirectory)).includes(RETIRED));
  await old.close();
  const sourceBytes = await directoryManifest(selected.sourceDirectory);
  const report = await prepareLegacyCutover(selected);
  assert.deepEqual(await directoryManifest(selected.sourceDirectory), sourceBytes);
  assert.equal(report.source_retired, true); assert.equal(report.deployment_switched, false);
  const target = { configuration: selected.configuration, stateDirectory: report.candidate_directory };
  await assert.rejects(createService(target), { code: 'AUTHORITY_PENDING' });
  for (const oldVersion of ['0.4', '0.5', '0.6']) {
    const module = await import('../officetown-service-v' + oldVersion + '/core.mjs');
    await assert.rejects(module.createService({ ...target, stateDirectory: selected.sourceDirectory }), { code: 'SOURCE_RETIRED' });
  }
  await assert.rejects(importLegacyCandidate({ ...selected, stateDirectory: join(selected.targetDirectory, 'illegal') }),
    { code: 'SOURCE_RETIRED' });
  await writeAuthority('imported', report);
  assert.deepEqual(await prepareLegacyCutover(selected), report);
  await assert.rejects(createService(target), { code: 'AUTHORITY_PENDING' });
  await writeAuthority('authority_switched', report);
  let successor = await createService(target); t.after(() => successor.close());
  assert.deepEqual(await call(successor, 'before'), before);
  const after = await call(successor, 'after');
  assert.deepEqual(await prepareLegacyCutover(selected), report); // No rewind of active successor.
  await successor.close(); await writeAuthority('complete', report);
  successor = await createService(target);
  assert.deepEqual(await call(successor, 'after'), after);
  assert.deepEqual(await directoryManifest(selected.sourceDirectory), sourceBytes);
  await assert.rejects(prepareLegacyCutover({ ...selected, migrationId: 'different' }), { code: 'MIGRATION_AUTHORITY_CONFLICT' });
});

for (const phase of ['after_source_fence', 'after_target_create', 'after_storage_commit', 'after_candidate_publish', 'after_source_retired']) {
  test('forward recovery after ' + phase + ' retains partial bytes and never reseeds a candidate', async t => {
    const { selected, old, writeAuthority, legacyService } = await fixture(t, phase);
    const accepted = await call(old, 'original'); await old.close();
    const sourceBytes = await directoryManifest(selected.sourceDirectory);
    await assert.rejects(prepareLegacyCutover({ ...selected, fault(step) {
      if (step === phase) throw new Error('injected-' + phase);
    } }), new RegExp('injected-' + phase));
    await assert.rejects(legacyService({ configuration: selected.configuration, stateDirectory: selected.sourceDirectory }),
      { code: 'SOURCE_RETIRED' });
    const retained = new Map();
    for (const entry of await readdir(selected.targetDirectory).catch(() => [])) {
      retained.set(entry, await directoryManifest(join(selected.targetDirectory, entry)));
    }
    const report = await prepareLegacyCutover(selected);
    for (const [entry, manifest] of retained) assert.deepEqual(await directoryManifest(join(selected.targetDirectory, entry)), manifest);
    const partial = ['after_target_create', 'after_storage_commit'].includes(phase);
    assert.ok(report.candidate_directory.endsWith(partial ? 'attempt-0001' : 'attempt-0000'));
    assert.deepEqual(await directoryManifest(selected.sourceDirectory), sourceBytes);
    await writeAuthority('authority_switched', report);
    const successor = await createService({ configuration: selected.configuration, stateDirectory: report.candidate_directory });
    t.after(() => successor.close()); assert.deepEqual(await call(successor, 'original'), accepted);
  });
}

test('imported candidate corruption fails closed without rebuilding or mutating old source', async t => {
  const { selected, old, writeAuthority } = await fixture(t, 'candidate-tamper'); await old.close();
  const report = await prepareLegacyCutover(selected); await writeAuthority('imported', report);
  const path = join(report.candidate_directory, 'legacy-import.json');
  await writeFile(path, JSON.stringify({ changed: true }), { mode: 0o600 });
  await assert.rejects(prepareLegacyCutover(selected), { code: 'MIGRATION_CANDIDATE_CHANGED' });
  assert.deepEqual(await readdir(selected.targetDirectory), ['attempt-0000']);
});

test('removing a pending authority gate cannot activate an imported candidate', async t => {
  const { selected, old } = await fixture(t, 'gate-missing'); await old.close();
  const report = await prepareLegacyCutover(selected);
  const path = join(report.candidate_directory, PENDING);
  await rename(path, join(report.candidate_directory, 'retained-pending.json'));
  await assert.rejects(createService({ configuration: selected.configuration, stateDirectory: report.candidate_directory }),
    { code: 'AUTHORITY_PENDING' });
});

test('candidate rejects forged authority, wrong selected target and changed source bytes', async t => {
  const { selected, old, writeAuthority } = await fixture(t, 'authority-tamper'); await old.close();
  const report = await prepareLegacyCutover(selected);
  const target = { configuration: selected.configuration, stateDirectory: report.candidate_directory };
  await writeAuthority('authority_switched', { ...report, candidate_directory: join(selected.targetDirectory, 'other') });
  await assert.rejects(createService(target), { code: 'AUTHORITY_PENDING' });
  await writeAuthority('authority_switched', report);
  const authority = JSON.parse(await readFile(selected.authorityPath)); authority.mac = '0'.repeat(64);
  await writeFile(selected.authorityPath, JSON.stringify(authority));
  await assert.rejects(createService(target), { code: 'AUTHORITY_INTEGRITY' });
  await writeAuthority('drained');
  await writeFile(join(selected.sourceDirectory, 'extra.json'), '{}', { mode: 0o600 });
  await assert.rejects(prepareLegacyCutover(selected), { code: 'MIGRATION_SOURCE_CONFLICT' });
  assert.ok((await readdir(report.candidate_directory)).includes(PENDING));
});

test('concurrent cutover invocation cannot acquire a second writer lease', async t => {
  const { selected, old } = await fixture(t, 'double-invocation'); await old.close();
  let release;
  const gate = new Promise(resolve => { release = resolve; });
  let arrived;
  const blocked = new Promise(resolve => { arrived = resolve; });
  const first = prepareLegacyCutover({ ...selected, async fault(phase) {
    if (phase === 'after_source_fence') { arrived(); await gate; }
  } });
  await blocked;
  await assert.rejects(prepareLegacyCutover(selected), { code: 'OWNER_ALREADY_RUNNING' });
  release(); const report = await first;
  assert.deepEqual(await prepareLegacyCutover(selected), report);
});
