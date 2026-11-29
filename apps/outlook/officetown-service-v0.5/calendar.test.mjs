import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdir, mkdtemp, readFile, readdir } from 'node:fs/promises';
import { join, resolve } from 'node:path';
import test from 'node:test';
import { createService } from './core.mjs';
import { createLabConfiguration } from './fixture.mjs';
import { createCheckpointStorage } from './storage.mjs';
import { createService as createSuccessor } from '../officetown-service-v0.6/core.mjs';
import { importLegacyCandidate } from '../officetown-service-v0.6/migration.mjs';
import { digest } from '../officetown-service-v0.6/protocol.mjs';

const evidence = process.env.OUTLOOK_SERVICE_EVIDENCE_DIRECTORY;
assert.ok(evidence, 'A fresh lab-owned evidence directory is required.');
await mkdir(evidence, { recursive: true, mode: 0o700 });
const run = await mkdtemp(join(resolve(evidence), 'calendar-rpc-'));
const mailbox_id = 'npc-a-mailbox';
let sequence = 0;
const request = (service, method, params) => service.request({ id: String(++sequence), method, params });
const state = service => request(service, 'read_state', { mailbox_id });
const capacity = service => request(service, 'capacity', { mailbox_id });
const project = (service, params) => request(service, 'project_calendar', params);

function projection(effect_id = 'calendar-effect-1') {
  return {
    mailbox_id,
    effect: { effect_id, world_id: 'scaling-lab-outlook', tenant_id: 'scaling-lab-outlook-tenant',
      meeting_id: 'meeting-one', principal_id: 'npc-a' },
    projection: { id: 'meeting-one', organizer: 'npc-b', version: 1, status: 'active',
      principal_id: 'npc-a', subject: 'Synthetic calendar', body: 'Fixture only. 原件',
      start: '2030-01-02T10:00:00Z', end: '2030-01-02T11:00:00Z',
      response: 'not_responded', reply_sequence: 0 },
  };
}

async function setup(t, name) {
  const configuration = createLabConfiguration();
  const stateDirectory = join(run, name);
  const service = await createService({ configuration, stateDirectory });
  t.after(() => service.close());
  return { configuration, stateDirectory, service };
}

async function manifest(directory) {
  const result = [];
  for (const name of (await readdir(directory)).sort()) {
    const bytes = await readFile(join(directory, name));
    result.push([name, bytes.length, createHash('sha256').update(bytes).digest('hex')]);
  }
  return result;
}

test('calendar RPC rejects malformed envelopes before effects, receipts or disk writes', async t => {
  const selected = await setup(t, 'shape');
  const before = await state(selected.service);
  const beforeCapacity = await capacity(selected.service);
  const files = await manifest(selected.stateDirectory);
  const valid = projection();
  const { meeting_id, ...incompleteEffect } = valid.effect;
  const malformed = [
    { ...valid, extra: true },
    { mailbox_id, effect: valid.effect },
    { ...valid, effect: null },
    { ...valid, effect: incompleteEffect },
    { ...valid, effect: { ...valid.effect, extra: true } },
    { ...valid, effect: { ...valid.effect, effect_id: '' } },
    { ...valid, effect: { ...valid.effect, principal_id: 'npc-a\n' } },
    { ...valid, projection: [] },
  ];
  for (const params of malformed) {
    await assert.rejects(project(selected.service, params), { code: 'INVALID_REQUEST' });
  }
  assert.deepEqual(await state(selected.service), before);
  assert.deepEqual(await capacity(selected.service), beforeCapacity);
  assert.deepEqual(await manifest(selected.stateDirectory), files);
});

for (const field of ['world_id', 'tenant_id', 'principal_id']) {
  test('calendar RPC binds ' + field + '; settled rejection survives restart without native effects', async t => {
    const selected = await setup(t, 'binding-' + field);
    const invalid = projection();
    invalid.effect[field] = 'foreign-' + field;
    const before = await state(selected.service);
    await assert.rejects(project(selected.service, invalid), { code: 'NATIVE_REJECTED' });
    assert.deepEqual(await state(selected.service), before);
    assert.equal((await capacity(selected.service)).operation_receipts.used, 1);
    await selected.service.close();
    const files = await manifest(selected.stateDirectory);
    const restarted = await createService(selected);
    t.after(() => restarted.close());
    await assert.rejects(project(restarted, invalid), { code: 'NATIVE_REJECTED' });
    await assert.rejects(project(restarted, projection()), { code: 'OPERATION_CONFLICT' });
    assert.deepEqual(await state(restarted), before);
    assert.deepEqual(await manifest(selected.stateDirectory), files);
    const valid = projection('new-authorized-effect');
    assert.equal((await project(restarted, valid)).present, true);
  });
}

test('calendar receipt replay, response and cancellation persist across v5 restart', async t => {
  const selected = await setup(t, 'restart');
  const initial = projection();
  const accepted = await project(selected.service, initial);
  assert.equal(accepted.present, true);
  assert.equal(accepted.meeting_version, 1);
  assert.equal(accepted.principal_id, 'npc-a');
  const calendar = (await state(selected.service)).calendar.state;
  assert.equal(calendar.events.length, 1);
  assert.equal(calendar.events[0].id, accepted.event_id);
  assert.deepEqual(calendar.meeting_projections[0].projection, initial.projection);
  const before = await state(selected.service);
  await selected.service.close();
  const files = await manifest(selected.stateDirectory);
  const restarted = await createService(selected);
  t.after(() => restarted.close());
  assert.deepEqual(await state(restarted), before);
  assert.deepEqual(await project(restarted, initial), accepted);
  await assert.rejects(project(restarted, { ...initial,
    projection: { ...initial.projection, subject: 'Conflicting same effect' } }), { code: 'OPERATION_CONFLICT' });
  assert.deepEqual(await manifest(selected.stateDirectory), files);
  const declined = projection('decline');
  declined.projection.response = 'decline';
  declined.projection.reply_sequence = 1;
  assert.equal((await project(restarted, declined)).present, false);
  const cancelled = projection('cancel');
  cancelled.projection = { id: 'meeting-one', organizer: 'npc-b', version: 2,
    status: 'cancelled', principal_id: 'npc-a' };
  const tombstone = await project(restarted, cancelled);
  const terminal = await state(restarted);
  assert.deepEqual(terminal.calendar.state.events, []);
  assert.deepEqual(terminal.calendar.state.meeting_projections[0].projection, cancelled.projection);
  await restarted.close();
  const recovered = await createService(selected);
  t.after(() => recovered.close());
  assert.deepEqual(await state(recovered), terminal);
  assert.deepEqual(await project(recovered, cancelled), tombstone);
  const resurrection = projection('resurrect');
  resurrection.projection.version = 3;
  await assert.rejects(project(recovered, resurrection), { code: 'NATIVE_REJECTED' });
  assert.deepEqual(await state(recovered), terminal);
});

test('v5 calendar import to v6 preserves native state, receipts and exact source bytes', { timeout: 60000 }, async t => {
  const selected = await setup(t, 'migration-source');
  const initial = projection();
  const accepted = await project(selected.service, initial);
  const invalid = projection('denied');
  invalid.effect.tenant_id = 'foreign-tenant';
  await assert.rejects(project(selected.service, invalid), { code: 'NATIVE_REJECTED' });
  const before = await state(selected.service);
  await selected.service.close();
  const filename = 'mailbox-' + digest(mailbox_id) + '.json';
  const { key } = JSON.parse(await readFile(join(selected.stateDirectory, 'checkpoint-key.json')));
  const sourceStorage = createCheckpointStorage({ directory: selected.stateDirectory,
    key: Buffer.from(key, 'hex'), assertHeld() {} });
  const original = JSON.parse(await readFile(join(selected.stateDirectory, filename)));
  const active = JSON.parse(await readFile(join(selected.stateDirectory, filename + '.v5.json')));
  const legacy = await sourceStorage.restore(filename, original, active);
  const files = await manifest(selected.stateDirectory);
  const target = { configuration: selected.configuration, sourceDirectory: selected.stateDirectory,
    stateDirectory: join(run, 'migration-successor') };
  const report = await importLegacyCandidate(target);
  assert.equal(report.source_retired, false);
  assert.equal(report.deployment_switched, false);
  assert.equal(report.mailboxes[0].operation_receipts, 2);
  assert.deepEqual(await manifest(selected.stateDirectory), files);
  const successor = await createSuccessor(target);
  t.after(() => successor.close());
  // Segmented storage moves audit history out of hot state, preserving its
  // exact bytes in the authenticated history reader rather than dropping it.
  const expected = structuredClone(before);
  expected.calendar.history = [];
  assert.deepEqual(await state(successor), expected);
  const history = successor.readHistory(mailbox_id, 0, 1)[0].history;
  assert.ok(before.calendar.history.length > 0);
  assert.deepEqual(history.native.calendar, before.calendar.history);
  assert.deepEqual(history.journal, legacy.document.durable.journal);
  assert.equal(history.first_event, 1);
  assert.equal(history.legacy_checkpoint_sha256, digest(legacy));
  assert.equal(history.legacy_checkpoint_sha256, report.mailboxes[0].checkpoint_sha256);
  assert.deepEqual(await project(successor, initial), accepted);
  await assert.rejects(project(successor, invalid), { code: 'NATIVE_REJECTED' });
  await assert.rejects(project(successor, { ...initial,
    projection: { ...initial.projection, subject: 'Changed imported effect' } }), { code: 'OPERATION_CONFLICT' });
  const updated = projection('update-after-migration');
  updated.projection.version = 2;
  updated.projection.subject = 'Updated after authenticated import';
  const next = await project(successor, updated);
  assert.equal(next.event_id, accepted.event_id);
  const after = await state(successor);
  await successor.close();
  const restarted = await createSuccessor(target);
  t.after(() => restarted.close());
  assert.deepEqual(await state(restarted), after);
  assert.deepEqual(await project(restarted, initial), accepted);
  assert.deepEqual(await project(restarted, updated), next);
  assert.deepEqual(await manifest(selected.stateDirectory), files);
});
