import assert from 'node:assert/strict';
import { createHash, createHmac } from 'node:crypto';
import test from 'node:test';
import { mkdir, mkdtemp, readFile, writeFile } from 'node:fs/promises';
import { join, resolve } from 'node:path';
import { createService } from './core.mjs';
import { createService as createPreviousService } from '../officetown-service-v0.2/core.mjs';
import { createLabConfiguration } from './fixture.mjs';
import { canonical, digest } from './protocol.mjs';

// Only product APIs are imported from the frozen predecessor. All runtime state
// belongs to this fresh lab evidence directory; no existing world is opened.
const evidence = process.env.OUTLOOK_SERVICE_EVIDENCE_DIRECTORY;
assert.ok(evidence, 'Set a fresh lab-owned OUTLOOK_SERVICE_EVIDENCE_DIRECTORY.');
await mkdir(evidence, { recursive: true, mode: 0o700 });
const run = await mkdtemp(join(resolve(evidence), 'service-compatibility-tests-'));
const binding = { principal_id: 'npc-a', task_id: 'compatibility-task', attempt_id: 'attempt-1' };
const mailbox_id = 'npc-a-mailbox';
let sequence = 0;
const request = (service, method, params) => service.request({ id: String(++sequence), method, params });
const json = value => ({ body: { content_type: 'application/json', text: JSON.stringify(value) } });
const file = byte => ({ '@odata.type': '#microsoft.graph.fileAttachment', name: `file-${byte}.bin`,
  contentType: 'application/octet-stream', contentBytes: Buffer.alloc(65536, byte).toString('base64') });
const message = () => ({ subject: 'Versioned synthetic request', body: { contentType: 'text', content: 'Exact bytes. 第二行' },
  toRecipients: [{ emailAddress: { address: 'npc-b@lab.invalid' } }],
  ccRecipients: [], replyTo: [], isRead: false });
const largeMessage = () => ({ ...message(), attachments: [file(71), file(147)] });
const call = (service, name, args, operation_id) => request(service, 'call_tool', {
  mailbox_id, binding, name, arguments: args, operation_id,
});
const state = service => request(service, 'read_state', { mailbox_id });
const checkpointPath = selected => join(selected.stateDirectory, 'mailbox-' + digest(mailbox_id) + '.json');
const checkpoint = async selected => JSON.parse(await readFile(checkpointPath(selected), 'utf8'));
async function setup(name, factory = createService) {
  const selected = { stateDirectory: join(run, name), configuration: createLabConfiguration() };
  return { ...selected, service: await factory(selected) };
}
function resignDurable(durable) {
  const { sha256, ...payload } = durable;
  return { ...payload, sha256: createHash('sha256').update(JSON.stringify(payload)).digest('hex') };
}
async function saveSigned(selected, saved) {
  const { key } = JSON.parse(await readFile(join(selected.stateDirectory, 'checkpoint-key.json'), 'utf8'));
  saved.mac = createHmac('sha256', Buffer.from(key, 'hex')).update(canonical(saved.document)).digest('hex');
  await writeFile(checkpointPath(selected), JSON.stringify(saved), { mode: 0o600 });
}

test('new mailbox defaults to owner-v0.3; large send and receipt survive restart exactly', { timeout: 30000 }, async t => {
  const selected = await setup('new-wire-restart');
  t.after(() => selected.service.close());
  assert.equal((await checkpoint(selected)).document.durable.version, 'outlook-officetown-owner-0.3');
  assert.equal((await request(selected.service, 'list_tools', { mailbox_id, binding })).tools.length, 42);
  const args = json({ message: largeMessage() });
  assert.ok(Buffer.byteLength(args.body.text) > 131072);
  const accepted = await call(selected.service, 'outlook_mail_send', args, 'large-send');
  assert.equal(accepted.result.structuredContent.status, 202);
  assert.equal(accepted.submission_ids.length, 1);
  const before = await state(selected.service);
  const submissions = await request(selected.service, 'submissions', { mailbox_id });
  assert.deepEqual(submissions[0].payload.attachments.map(item => item.contentBytes),
    largeMessage().attachments.map(item => item.contentBytes));
  assert.notEqual(submissions[0].delivery_status, 'delivered');
  await selected.service.close();
  const recovered = await createService(selected);
  t.after(() => recovered.close());
  assert.deepEqual(await state(recovered), before);
  assert.deepEqual(await request(recovered, 'submissions', { mailbox_id }), submissions);
  assert.deepEqual(await call(recovered, 'outlook_mail_send', args, 'large-send'), accepted);
  assert.equal((await checkpoint(selected)).document.durable.version, 'outlook-officetown-owner-0.3');
});

test('legacy oversized create/send refusals replay under frozen owner-v0.1 without migration', { timeout: 30000 }, async t => {
  const selected = await setup('legacy-rejection-replay', createPreviousService);
  t.after(() => selected.service.close());
  await call(selected.service, 'outlook_mail_create_draft', json(message()), 'legacy-small');
  const calls = [
    ['outlook_mail_create_draft', json(largeMessage()), 'legacy-large-create'],
    ['outlook_mail_send', json({ message: largeMessage() }), 'legacy-large-send'],
  ];
  for (const [name, args, id] of calls) {
    await assert.rejects(call(selected.service, name, args, id), { code: 'NATIVE_REJECTED' });
  }
  const before = await state(selected.service);
  const saved = await checkpoint(selected);
  assert.equal(saved.document.durable.version, 'outlook-officetown-owner-0.1');
  assert.ok(saved.document.durable.journal.some(item => item.event.name === 'outlook_mail_send'));
  const bytes = await readFile(checkpointPath(selected), 'utf8');
  await selected.service.close();
  const recovered = await createService(selected);
  t.after(() => recovered.close());
  assert.deepEqual(await state(recovered), before);
  assert.equal(await readFile(checkpointPath(selected), 'utf8'), bytes, 'Startup must not rewrite a legacy checkpoint.');
  assert.equal((await request(recovered, 'list_tools', { mailbox_id, binding })).tools.length, 42);
  for (const [name, args, id] of calls) {
    await assert.rejects(call(recovered, name, args, id), { code: 'NATIVE_REJECTED' });
    await assert.rejects(call(recovered, name, args, id + '-new-operation'), { code: 'NATIVE_REJECTED' });
  }
  assert.deepEqual(await state(recovered), before);
  assert.equal((await checkpoint(selected)).document.durable.version, 'outlook-officetown-owner-0.1');
  await recovered.close();
  const twice = await createService(selected);
  t.after(() => twice.close());
  assert.deepEqual(await state(twice), before);
});

for (const scenario of [
  { name: 'signed-unknown-version', code: 'CHECKPOINT_OWNER_VERSION_UNSUPPORTED' },
  { name: 'invalid-signature-before-version', code: 'CHECKPOINT_INTEGRITY', badSignature: true },
  { name: 'config-binding-before-version', code: 'CHECKPOINT_BINDING_MISMATCH', field: 'configuration_hash', value: 'f'.repeat(64) },
  { name: 'mailbox-binding-before-version', code: 'CHECKPOINT_BINDING_MISMATCH', field: 'mailbox_id', value: 'another-mailbox' },
]) {
  test(scenario.name + ' refuses startup without rewriting checkpoint', { timeout: 30000 }, async t => {
    const selected = await setup(scenario.name);
    t.after(() => selected.service.close());
    await selected.service.close();
    const original = await readFile(checkpointPath(selected), 'utf8');
    const saved = JSON.parse(original);
    saved.document.durable.version = 'outlook-officetown-owner-unknown';
    saved.document.durable = resignDurable(saved.document.durable);
    if (scenario.field) saved.document[scenario.field] = scenario.value;
    await saveSigned(selected, saved);
    if (scenario.badSignature) {
      saved.mac = (saved.mac[0] === '0' ? '1' : '0') + saved.mac.slice(1);
      await writeFile(checkpointPath(selected), JSON.stringify(saved), { mode: 0o600 });
    }
    const rejectedBytes = await readFile(checkpointPath(selected), 'utf8');
    await assert.rejects(createService(selected), { code: scenario.code });
    assert.equal(await readFile(checkpointPath(selected), 'utf8'), rejectedBytes);
    // Restore only this deliberately modified fresh fixture, then prove startup
    // failure released the lease; no production checkpoint is ever opened.
    await writeFile(checkpointPath(selected), original, { mode: 0o600 });
    const recovered = await createService(selected);
    t.after(() => recovered.close());
    assert.equal((await request(recovered, 'health', {})).fenced_mailboxes, 0);
  });
}
