import assert from 'node:assert/strict';
import { createHmac } from 'node:crypto';
import { mkdir, mkdtemp, readFile, writeFile } from 'node:fs/promises';
import { join, resolve } from 'node:path';
import test from 'node:test';
import { createService } from './core.mjs';
import { createLabConfiguration } from './fixture.mjs';
import { LIMITS, canonical, digest } from './protocol.mjs';

const evidence = process.env.OUTLOOK_SERVICE_EVIDENCE_DIRECTORY;
assert.ok(evidence, 'Fresh lab evidence is required.');
await mkdir(evidence, { recursive: true, mode: 0o700 });
const run = await mkdtemp(join(resolve(evidence), 'capacity-tests-'));
const bounded = { timeout: 30000 };
const mailbox_id = 'npc-a-mailbox';
const binding = { principal_id: 'npc-a', task_id: 'capacity', attempt_id: 'one' };
let sequence = 0;
const request = (service, method, params) => service.request({ id: String(++sequence), method, params });
const capacity = (service, extra = {}) => request(service, 'capacity', { mailbox_id, ...extra });
const path = selected => join(selected.stateDirectory, 'mailbox-' + digest(mailbox_id) + '.json');
async function setup(name) {
  const selected = { configuration: createLabConfiguration(), stateDirectory: join(run, name) };
  return { ...selected, service: await createService(selected) };
}
function quota(value) {
  assert.deepEqual(Object.keys(value).sort(), ['limit', 'remaining', 'used']);
  for (const number of Object.values(value)) assert.ok(Number.isSafeInteger(number) && number >= 0);
  assert.equal(value.used + value.remaining, value.limit);
}

test('private capacity has bounded counters only and consumes no journal, receipts or checkpoint writes', bounded, async t => {
  const selected = await setup('diagnostics');
  t.after(() => selected.service.close());
  const before = await readFile(path(selected), 'utf8');
  const first = await capacity(selected.service, { expected_owner_epoch: selected.service.epoch });
  assert.deepEqual(Object.keys(first).sort(), ['checkpoint_bytes', 'native', 'operation_receipts', 'owner_version', 'queued_requests']);
  assert.equal(first.owner_version, 'outlook-officetown-owner-0.3');
  for (const name of ['operation_receipts', 'queued_requests', 'checkpoint_bytes']) quota(first[name]);
  assert.equal(first.operation_receipts.used, 0);
  assert.equal(first.queued_requests.used, 1, 'Includes this serialized diagnostics request.');
  assert.equal(first.checkpoint_bytes.used, Buffer.byteLength(before));
  assert.deepEqual(Object.keys(first.native).sort(), ['busy', 'fenced', 'inbound_effects', 'journal_bytes', 'journal_events']);
  for (const name of ['journal_events', 'journal_bytes', 'inbound_effects']) quota(first.native[name]);
  assert.equal(first.native.fenced, false);
  assert.equal(first.native.busy, false);
  assert.equal(first.native.journal_events.used, 0);
  assert.deepEqual(await capacity(selected.service), first);
  await assert.rejects(capacity(selected.service, { expected_owner_epoch: 'old-epoch' }), { code: 'OWNER_EPOCH_MISMATCH' });
  assert.equal(await readFile(path(selected), 'utf8'), before);
  first.native.journal_events.used = 100;
  assert.equal((await capacity(selected.service)).native.journal_events.used, 0);
  await selected.service.close();
  await assert.rejects(capacity(selected.service), { code: 'OWNER_FENCED' });
});

test('signed synthetic receipt-capacity fixture retains actual replay and rejects fresh operations across restart', bounded, async t => {
  const selected = await setup('receipt-exhaustion');
  t.after(() => selected.service.close());
  const params = { mailbox_id, binding, name: 'outlook_mail_list', arguments: {}, operation_id: 'actual-receipt' };
  const result = await request(selected.service, 'call_tool', params);
  const oldEpoch = selected.service.epoch;
  await selected.service.close();
  const saved = JSON.parse(await readFile(path(selected), 'utf8'));
  assert.equal(saved.document.operations.length, 1);
  // This is a bounded signed storage fixture, NOT ten thousand runtime actions.
  for (let index = 1; index < LIMITS.operationsPerMailbox; index += 1) {
    saved.document.operations.push(['synthetic-receipt-' + index, { digest: '0'.repeat(64), result: {} }]);
  }
  const { key } = JSON.parse(await readFile(join(selected.stateDirectory, 'checkpoint-key.json'), 'utf8'));
  saved.mac = createHmac('sha256', Buffer.from(key, 'hex')).update(canonical(saved.document)).digest('hex');
  await writeFile(path(selected), JSON.stringify(saved), { mode: 0o600 });
  const before = await readFile(path(selected), 'utf8');
  const recovered = await createService(selected);
  t.after(() => recovered.close());
  assert.deepEqual((await capacity(recovered)).operation_receipts, { used: 10000, limit: 10000, remaining: 0 });
  assert.deepEqual(await request(recovered, 'call_tool', params), result);
  await assert.rejects(request(recovered, 'call_tool', { ...params, expected_owner_epoch: oldEpoch }), { code: 'OWNER_EPOCH_MISMATCH' });
  await assert.rejects(request(recovered, 'call_tool', { ...params, operation_id: 'new-operation' }), { code: 'OPERATION_CAPACITY' });
  assert.equal(await readFile(path(selected), 'utf8'), before);
  await recovered.close();
  const twice = await createService(selected);
  t.after(() => twice.close());
  assert.equal((await capacity(twice)).operation_receipts.remaining, 0);
  assert.deepEqual(await request(twice, 'call_tool', params), result);
  await assert.rejects(request(twice, 'call_tool', { ...params, operation_id: 'still-new' }), { code: 'OPERATION_CAPACITY' });
  assert.equal(await readFile(path(selected), 'utf8'), before);
});

test('native lifetime connection refusal survives restart without evicting earlier sessions', bounded, async t => {
  const selected = await setup('connection-lifetime');
  t.after(() => selected.service.close());
  for (let index = 0; index < 64; index += 1) {
    const tools = await request(selected.service, 'list_tools', { mailbox_id,
      binding: { ...binding, task_id: 'lifetime-' + index } });
    assert.equal(tools.tools.length, 42);
  }
  const first = { mailbox_id, binding: { ...binding, task_id: 'lifetime-0' } };
  const extra = { mailbox_id, binding: { ...binding, task_id: 'lifetime-64' } };
  await assert.rejects(request(selected.service, 'list_tools', extra), { code: 'NATIVE_REJECTED' });
  assert.equal((await request(selected.service, 'list_tools', first)).tools.length, 42);
  const before = await request(selected.service, 'read_state', { mailbox_id });
  await selected.service.close();
  const recovered = await createService(selected);
  t.after(() => recovered.close());
  assert.deepEqual(await request(recovered, 'read_state', { mailbox_id }), before);
  await assert.rejects(request(recovered, 'list_tools', extra), { code: 'NATIVE_REJECTED' });
  assert.equal((await request(recovered, 'list_tools', first)).tools.length, 42);
  assert.deepEqual(await request(recovered, 'read_state', { mailbox_id }), before);
  assert.equal((await capacity(recovered)).native.fenced, false);
});
