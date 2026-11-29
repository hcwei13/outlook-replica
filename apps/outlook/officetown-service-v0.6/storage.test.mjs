import assert from 'node:assert/strict';
import { createHmac } from 'node:crypto';
import { link, mkdtemp, mkdir, open, readFile, symlink } from 'node:fs/promises';
import { join, resolve } from 'node:path';
import { DatabaseSync } from 'node:sqlite';
import { gzipSync, gunzipSync } from 'node:zlib';
import test from 'node:test';
import { createService } from './core.mjs';
import { createLabConfiguration } from './fixture.mjs';
import { STORAGE_FORMAT } from './storage.mjs';
import { canonical } from './protocol.mjs';

const evidence = process.env.OUTLOOK_SERVICE_EVIDENCE_DIRECTORY;
assert.ok(evidence, 'A fresh lab-owned evidence directory is required.');
await mkdir(evidence, { recursive: true, mode: 0o700 });
const run = await mkdtemp(join(resolve(evidence), 'segmented-tests-'));
const mailbox_id = 'npc-a-mailbox';
const binding = { principal_id: 'npc-a', task_id: 'storage-task', attempt_id: 'storage-attempt' };
let sequence = 0;
const request = (service, method, params) => service.request({ id: String(++sequence), method, params });
const call = (service, name, args, operation_id) => request(service, 'call_tool', {
  mailbox_id, binding, name, arguments: args, operation_id,
});
const state = service => request(service, 'read_state', { mailbox_id });
const capacity = service => request(service, 'capacity', { mailbox_id });
const json = value => ({ body: { content_type: 'application/json', text: JSON.stringify(value) } });
const message = content => ({ subject: 'Segmented synthetic state', body: { contentType: 'text', content },
  toRecipients: [{ emailAddress: { address: 'npc-b@lab.invalid' } }], ccRecipients: [], replyTo: [], isRead: false });
const content = result => JSON.parse(result.result.structuredContent.body.data);
async function setup(t, name) {
  const selected = { configuration: createLabConfiguration(), stateDirectory: join(run, name) };
  selected.service = await createService(selected);
  t.after(() => selected.service.close());
  return selected;
}
async function restart(selected) {
  await selected.service.close();
  selected.service = await createService(selected);
  return selected.service;
}

test('active state, exact durable receipts and rejection recover atomically across restart', async t => {
  const selected = await setup(t, 'restart');
  const args = json(message('Exact UTF-8 bytes. 第二行'));
  const accepted = await call(selected.service, 'outlook_mail_create_draft', args, 'draft-1');
  await assert.rejects(call(selected.service, 'unknown', {}, 'refusal-1'), { code: 'NATIVE_REJECTED' });
  const before = await state(selected.service), oldEpoch = selected.service.epoch;
  const stats = await capacity(selected.service);
  assert.equal(stats.native.journal_events.used, 0);
  assert.equal(stats.storage.format, STORAGE_FORMAT);
  assert.equal(stats.operation_receipts.used, 2);
  await restart(selected);
  assert.deepEqual(await state(selected.service), before);
  assert.deepEqual(await call(selected.service, 'outlook_mail_create_draft', args, 'draft-1'), accepted);
  await assert.rejects(call(selected.service, 'unknown', {}, 'refusal-1'), { code: 'NATIVE_REJECTED' });
  await assert.rejects(call(selected.service, 'outlook_mail_create_draft', json(message('conflict')), 'draft-1'), { code: 'OPERATION_CONFLICT' });
  await assert.rejects(request(selected.service, 'call_tool', { mailbox_id, binding, name: 'outlook_mail_create_draft',
    arguments: args, operation_id: 'draft-1', expected_owner_epoch: oldEpoch }), { code: 'OWNER_EPOCH_MISMATCH' });
  assert.equal((await capacity(selected.service)).storage.generation, stats.storage.generation);
  assert.equal(selected.service.readHistory(mailbox_id, 0, 16).length, stats.storage.generation);
});

test('native contacts settings and personal calendar remain active after history compaction', async t => {
  const selected = await setup(t, 'domains');
  const contact = content(await call(selected.service, 'outlook_contact_create', json({ displayName: 'Persistent contact',
    emailAddresses: [{ name: 'primary', address: 'synthetic@lab.invalid' }] }), 'contact'));
  await call(selected.service, 'outlook_mailbox_settings_update', json({ dateFormat: 'dd/MM/yyyy' }), 'settings');
  const event = content(await call(selected.service, 'outlook_event_create', json({ subject: 'Persistent appointment',
    start: { dateTime: '2030-01-01T09:00:00.0000000', timeZone: 'UTC' },
    end: { dateTime: '2030-01-01T10:00:00.0000000', timeZone: 'UTC' } }), 'event'));
  const before = await state(selected.service);
  await restart(selected);
  assert.deepEqual(await state(selected.service), before);
  assert.equal(content(await call(selected.service, 'outlook_contact_get', { contact_id: contact.id }, 'get-contact')).displayName, 'Persistent contact');
  assert.equal(content(await call(selected.service, 'outlook_event_get', { event_id: event.id }, 'get-event')).subject, 'Persistent appointment');
  assert.equal(content(await call(selected.service, 'outlook_mailbox_settings_get', {}, 'get-settings')).dateFormat, 'dd/MM/yyyy');
});

test('single-writer lease rejects a concurrent owner and principal binding is enforced', async t => {
  const selected = await setup(t, 'lease');
  await assert.rejects(createService(selected), { code: 'OWNER_ALREADY_RUNNING' });
  await assert.rejects(request(selected.service, 'call_tool', { mailbox_id,
    binding: { ...binding, principal_id: 'npc-b' }, name: 'outlook_mail_list', arguments: {}, operation_id: 'foreign' }),
  { code: 'PRINCIPAL_MISMATCH' });
});

test('directory capacity stops new effects while preserving reads and original receipt replay', async t => {
  const selected = await setup(t, 'capacity');
  const args = json(message('before high water'));
  const accepted = await call(selected.service, 'outlook_mail_create_draft', args, 'before-cap');
  const before = await state(selected.service);
  const filler = await open(join(selected.stateDirectory, 'operator-backup.sparse'), 'wx', 0o600);
  await filler.truncate(2 * 1024 ** 3); await filler.close();
  await assert.rejects(call(selected.service, 'outlook_mail_create_draft', args, 'after-cap'), { code: 'STORAGE_CAPACITY' });
  assert.deepEqual(await state(selected.service), before);
  assert.deepEqual(await call(selected.service, 'outlook_mail_create_draft', args, 'before-cap'), accepted);
});

for (const mutation of ['head-mac','missing-receipt','missing-segment']) {
  test('tamper ' + mutation + ' fails closed and never silently falls back', async t => {
    const selected = await setup(t, mutation);
    await call(selected.service, 'outlook_mail_list', {}, 'list');
    await selected.service.close();
    const db = new DatabaseSync(join(selected.stateDirectory, 'store-v6.sqlite'));
    if (mutation === 'head-mac') db.prepare('UPDATE heads SET mac=? WHERE mailbox=?').run('0'.repeat(64), mailbox_id);
    if (mutation === 'missing-receipt') db.prepare('DELETE FROM receipts WHERE mailbox=?').run(mailbox_id);
    if (mutation === 'missing-segment') db.prepare('DELETE FROM segments WHERE mailbox=? AND generation=1').run(mailbox_id);
    db.close();
    await assert.rejects(createService(selected), { code: 'STORAGE_INTEGRITY' });
    await assert.rejects(createService(selected), { code: 'STORAGE_INTEGRITY' });
  });
}

test('unexpected symlink is rejected before a new native effect', async t => {
  const selected = await setup(t, 'symlink');
  const before = await state(selected.service);
  await symlink('configuration.json', join(selected.stateDirectory, 'unexpected-link'));
  await assert.rejects(call(selected.service, 'outlook_mail_list', {}, 'blocked'), { code: 'INVALID_PRIVATE_FILE' });
  assert.deepEqual(await state(selected.service), before);
});

test('unexpected hardlink is rejected before a new native effect', async t => {
  const selected = await setup(t, 'hardlink');
  const before = await state(selected.service);
  await link(join(selected.stateDirectory, 'configuration.json'), join(run, 'linked-configuration.json'));
  await assert.rejects(call(selected.service, 'outlook_mail_list', {}, 'blocked'), { code: 'INVALID_PRIVATE_FILE' });
  assert.deepEqual(await state(selected.service), before);
});

test('history parent linkage is checked across a paginated read boundary', async t => {
  const selected = await setup(t, 'history-chain');
  await call(selected.service, 'outlook_mailbox_settings_get', {}, 'one');
  await call(selected.service, 'outlook_mailbox_settings_get', {}, 'two');
  const db = new DatabaseSync(join(selected.stateDirectory, 'store-v6.sqlite'));
  const saved = db.prepare('SELECT data FROM segments WHERE mailbox=? AND generation=2').get(mailbox_id);
  const segment = JSON.parse(gunzipSync(saved.data));
  segment.parent = '0'.repeat(64);
  // Trusted fault injection: an individually signed but disconnected record.
  const key = Buffer.from(JSON.parse(await readFile(join(selected.stateDirectory, 'checkpoint-key.json'))).key, 'hex');
  const mac = createHmac('sha256', key).update(canonical(segment)).digest('hex');
  db.prepare('UPDATE segments SET data=?,mac=? WHERE mailbox=? AND generation=2')
    .run(gzipSync(JSON.stringify(segment)), mac, mailbox_id);
  db.close();
  assert.throws(() => selected.service.readHistory(mailbox_id, 1, 1), { code: 'STORAGE_INTEGRITY' });
});

test('active upload handle, exact bytes and accepted submission survive compaction and restart', { timeout: 60000 }, async t => {
  const selected = await setup(t, 'upload');
  const created = content(await call(selected.service, 'outlook_mail_create_draft', json(message('upload')), 'draft'));
  const upload = async (name, args, id) => {
    const result = await call(selected.service, 'outlook_mail_attachment_upload_' + name, args, id);
    assert.equal(result.result.isError, false);
    return JSON.parse(result.result.content[0].text);
  };
  const total = 4194304, chunkSize = 131072;
  const handle = (await upload('create', { message_id: created.id,
    attachment_item: { attachmentType: 'file', name: 'exact.bin', size: total } }, 'upload')).session_handle;
  const chunk = index => ({ session_handle: handle, start: index * chunkSize, end: (index + 1) * chunkSize - 1,
    total, content_base64: Buffer.alloc(chunkSize, 71).toString('base64') });
  await upload('chunk', chunk(0), 'chunk-0');
  const before = await state(selected.service);
  await restart(selected);
  assert.deepEqual(await state(selected.service), before);
  for (let index = 1; index < 32; index++) await upload('chunk', chunk(index), 'chunk-' + index);
  const send = await call(selected.service, 'outlook_mail_send_draft', { message_id: created.id }, 'send');
  assert.equal(send.result.structuredContent.status, 202);
  const submitted = await request(selected.service, 'submissions', { mailbox_id });
  assert.equal(submitted[0].payload.attachments[0].contentBytes, Buffer.alloc(total, 71).toString('base64'));
  await restart(selected);
  assert.deepEqual(await request(selected.service, 'submissions', { mailbox_id }), submitted);
  const advanced = await request(selected.service, 'advance_submission', { mailbox_id, submission_id: send.submission_ids[0] });
  await restart(selected);
  assert.deepEqual(await request(selected.service, 'advance_submission', { mailbox_id, submission_id: send.submission_ids[0] }), advanced);
  assert.equal((await state(selected.service)).mail.state.messages.filter(value => value.parentFolderId === 'npc-a-sent').length, 1);
  const allHistory = [];
  let after = 0;
  for (;;) {
    const page = selected.service.readHistory(mailbox_id, after, 8);
    if (!page.length) break;
    allHistory.push(...page); after = page.at(-1).generation;
  }
  const ordinals = allHistory.flatMap(item => item.history.native.mail.uploads.map(value => value.ordinal));
  assert.deepEqual(ordinals, ordinals.map((_, index) => index + 1));
  assert.ok(allHistory.some(item => item.history.native.mail.blobs.some(blob => blob.chunks.length > 0)));
});

test('projection receipt remains exact after rule-style move and restart', async t => {
  const selected = await setup(t, 'projection');
  const definition = selected.configuration.mailboxes[0];
  const effect = { effect_id: 'incoming', world_id: selected.configuration.world_id,
    ...definition.configuration.settings.seed.binding, thread_id: 'thread' };
  const incoming = { ...message('typed notification'), from: { emailAddress: { address: 'npc-b@lab.invalid' } },
    receivedDateTime: '2030-01-01T00:00:00.000Z', conversationId: 'conversation', attachments: [] };
  delete incoming.isRead;
  const projected = await request(selected.service, 'project_inbound', { mailbox_id, effect, message: incoming });
  const moved = content(await call(selected.service, 'outlook_mail_move', { message_id: projected.message_id,
    ...json({ destinationId: 'npc-a-archive' }) }, 'rule-move'));
  assert.notEqual(moved.id, projected.message_id);
  await restart(selected);
  assert.deepEqual(await request(selected.service, 'project_inbound', { mailbox_id, effect, message: incoming }), projected);
  assert.equal((await state(selected.service)).mail.state.messages.length, 1);
  assert.equal((await state(selected.service)).mail.state.messages[0].id, moved.id);
});

test('failed atomic commit fences owner; restart recovers original operation without duplicate effect', async t => {
  const selected = await setup(t, 'commit-failure');
  const before = await state(selected.service);
  const db = new DatabaseSync(join(selected.stateDirectory, 'store-v6.sqlite'));
  db.exec("CREATE TRIGGER reject_receipt BEFORE INSERT ON receipts BEGIN SELECT RAISE(FAIL,'injected disk failure'); END");
  const args = json(message('transaction fence'));
  await assert.rejects(call(selected.service, 'outlook_mail_create_draft', args, 'unknown'), { code: 'PERSISTENCE_UNKNOWN' });
  await assert.rejects(state(selected.service), { code: 'OWNER_FENCED' });
  db.exec('DROP TRIGGER reject_receipt'); db.close();
  await restart(selected);
  assert.deepEqual(await state(selected.service), before);
  const accepted = await call(selected.service, 'outlook_mail_create_draft', args, 'unknown');
  await restart(selected);
  assert.deepEqual(await call(selected.service, 'outlook_mail_create_draft', args, 'unknown'), accepted);
  assert.equal((await state(selected.service)).mail.state.messages.length, 1);
});

test('finite history exercise exceeds both former lifetime journal and receipt limits without increasing hot limits', { timeout: 300000 }, async t => {
  const selected = await setup(t, 'cross-lifetime');
  for (let index = 0; index < 10005; index++) {
    if (index < 4105) await call(selected.service, 'outlook_mailbox_settings_update',
      json({ dateFormat: index % 2 ? 'dd/MM/yyyy' : 'yyyy-MM-dd' }), 'write-' + index);
    else await call(selected.service, 'outlook_mailbox_settings_get', {}, 'read-' + index);
  }
  const stats = await capacity(selected.service);
  assert.equal(stats.native.journal_events.limit, 4096);
  assert.equal(stats.native.journal_events.used, 0);
  assert.equal(stats.operation_receipts.used, 10005);
  assert.equal(stats.storage.generation, 10006);
  const before = await state(selected.service);
  await restart(selected);
  assert.deepEqual(await state(selected.service), before);
  await call(selected.service, 'outlook_mailbox_settings_update', json({ dateFormat: 'yyyy-MM-dd' }), 'write-0');
  assert.equal((await capacity(selected.service)).storage.generation, stats.storage.generation);
});
