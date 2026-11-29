import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { lstat, mkdir, mkdtemp, open, readFile, readdir, writeFile } from 'node:fs/promises';
import { join, resolve } from 'node:path';
import test from 'node:test';
import { createService } from './core.mjs';
import { createLabConfiguration } from './fixture.mjs';
import { importLegacyCandidate } from './migration.mjs';
import { digest } from './protocol.mjs';
import { createCheckpointStorage } from '../officetown-service-v0.5/storage.mjs';

const evidence = process.env.OUTLOOK_SERVICE_EVIDENCE_DIRECTORY;
assert.ok(evidence, 'A fresh lab-owned evidence directory is required.');
await mkdir(evidence, { recursive: true, mode: 0o700 });
const run = await mkdtemp(join(resolve(evidence), 'migration-tests-'));
const mailbox_id = 'npc-a-mailbox';
const binding = { principal_id: 'npc-a', task_id: 'migration-task', attempt_id: 'migration-attempt' };
let sequence = 0;
const request = (service, method, params) => service.request({ id: String(++sequence), method, params });
const call = (service, name, args, operation_id) => request(service, 'call_tool', {
  mailbox_id, binding, name, arguments: args, operation_id,
});
const state = service => request(service, 'read_state', { mailbox_id });
const json = value => ({ body: { content_type: 'application/json', text: JSON.stringify(value) } });
const message = subject => ({ subject, body: { contentType: 'text', content: '原字节 migration exact' },
  toRecipients: [{ emailAddress: { address: 'npc-b@lab.invalid' } }], ccRecipients: [], replyTo: [], isRead: false });
const content = result => JSON.parse(result.result.structuredContent.body.data);

async function manifest(directory) {
  const result = [];
  for (const name of (await readdir(directory)).sort()) {
    const bytes = await readFile(join(directory, name));
    result.push([name, bytes.length, createHash('sha256').update(bytes).digest('hex')]);
  }
  return result;
}
async function legacyCheckpoint(directory, version) {
  const filename = 'mailbox-' + digest(mailbox_id) + '.json';
  const { key } = JSON.parse(await readFile(join(directory, 'checkpoint-key.json')));
  const storage = createCheckpointStorage({ directory, key: Buffer.from(key, 'hex'), assertHeld() {} });
  const original = JSON.parse(await readFile(join(directory, filename)));
  const active = version === '0.5' ? JSON.parse(await readFile(join(directory, filename + '.v5.json'))) : null;
  return storage.restore(filename, original, active);
}
async function source(t, name, version = '0.5') {
  const { createService: legacyService } = await import('../officetown-service-v' + version + '/core.mjs');
  const configuration = createLabConfiguration();
  const sourceDirectory = join(run, name + '-source'), stateDirectory = join(run, name + '-candidate');
  const service = await legacyService({ configuration, stateDirectory: sourceDirectory });
  t.after(() => service.close());
  return { configuration, sourceDirectory, stateDirectory, service };
}

for (const version of ['0.4', '0.5']) {
  test('authenticated v' + version + ' offline candidate preserves receipts, history, upload and submission identity', { timeout: 60000 }, async t => {
    const selected = await source(t, 'positive-' + version, version);
    const args = json(message('accepted-send'));
    const drafted = await call(selected.service, 'outlook_mail_create_draft', args, 'draft');
    const id = content(drafted).id;
    const send = await call(selected.service, 'outlook_mail_send_draft', { message_id: id }, 'send');
    const uploading = content(await call(selected.service, 'outlook_mail_create_draft', json(message('pending-upload')), 'upload-draft'));
    const uploadResult = await call(selected.service, 'outlook_mail_attachment_upload_create', { message_id: uploading.id,
      attachment_item: { attachmentType: 'file', name: 'migration.bin', size: 4194304 } }, 'upload');
    const handle = JSON.parse(uploadResult.result.content[0].text).session_handle;
    const chunk = index => ({ session_handle: handle, start: index * 131072, end: (index + 1) * 131072 - 1,
      total: 4194304, content_base64: Buffer.alloc(131072, 82).toString('base64') });
    const firstChunk = await call(selected.service, 'outlook_mail_attachment_upload_chunk', chunk(0), 'chunk-0');
    assert.equal(firstChunk.result.isError, false);
    await assert.rejects(call(selected.service, 'unknown', {}, 'rejected'), { code: 'NATIVE_REJECTED' });
    const before = await state(selected.service);
    const submissions = await request(selected.service, 'submissions', { mailbox_id });
    const receiptCount = (await request(selected.service, 'capacity', { mailbox_id })).operation_receipts.used;
    await selected.service.close();
    const legacy = await legacyCheckpoint(selected.sourceDirectory, version);
    const sourceBefore = await manifest(selected.sourceDirectory);
    const report = await importLegacyCandidate(selected);
    assert.equal(report.source_retired, false);
    assert.equal(report.deployment_switched, false);
    assert.equal(report.mailboxes[0].operation_receipts, receiptCount);
    assert.deepEqual(await manifest(selected.sourceDirectory), sourceBefore);
    let successor = await createService(selected);
    t.after(() => successor.close());
    // The successor deliberately moves audit events out of hot read_state.
    // Compare every other field exactly and account for precisely the archived
    // events, retaining pending-upload reserved credits and all identity fields.
    const expected = structuredClone(before);
    const archivedUploadBytes = before.uploads.events.reduce((sum, event) => sum + Buffer.byteLength(JSON.stringify(event)), 0);
    assert.ok(archivedUploadBytes > 0);
    assert.equal(before.uploads.ledgers.upload_event_slots, before.uploads.events.length);
    expected.uploads.events = [];
    expected.uploads.ledgers.upload_event_slots = 0;
    expected.uploads.ledgers.upload_history_bytes -= archivedUploadBytes;
    assert.deepEqual(await state(successor), expected);
    const history = successor.readHistory(mailbox_id, 0, 1)[0].history;
    assert.deepEqual(history.journal, legacy.document.durable.journal);
    assert.equal(history.first_event, 1);
    assert.equal(history.legacy_checkpoint_sha256, digest(legacy));
    assert.equal(history.legacy_checkpoint_sha256, report.mailboxes[0].checkpoint_sha256);
    assert.deepEqual(history.native.mail.uploads, before.uploads.events);
    assert.deepEqual(history.native.mail.blobs.flatMap(blob => blob.chunks), [chunk(0).content_base64]);
    assert.deepEqual(await request(successor, 'submissions', { mailbox_id }), submissions);
    assert.deepEqual(await call(successor, 'outlook_mail_create_draft', args, 'draft'), drafted);
    assert.deepEqual(await call(successor, 'outlook_mail_send_draft', { message_id: id }, 'send'), send);
    assert.deepEqual(await call(successor, 'outlook_mail_attachment_upload_chunk', chunk(0), 'chunk-0'), firstChunk);
    await assert.rejects(call(successor, 'unknown', {}, 'rejected'), { code: 'NATIVE_REJECTED' });
    await assert.rejects(call(successor, 'outlook_mail_create_draft', json(message('conflict')), 'draft'), { code: 'OPERATION_CONFLICT' });
    const nextChunk = await call(successor, 'outlook_mail_attachment_upload_chunk', chunk(1), 'chunk-1');
    assert.equal(nextChunk.result.isError, false);
    const advanced = await request(successor, 'advance_submission', { mailbox_id, submission_id: send.submission_ids[0] });
    await successor.close(); successor = await createService(selected);
    assert.deepEqual(await call(successor, 'outlook_mail_attachment_upload_chunk', chunk(1), 'chunk-1'), nextChunk);
    assert.deepEqual(await request(successor, 'advance_submission', { mailbox_id, submission_id: send.submission_ids[0] }), advanced);
    assert.deepEqual(await manifest(selected.sourceDirectory), sourceBefore);
    await assert.rejects(importLegacyCandidate(selected), { code: 'EEXIST' });
  });
}

test('import requires stopped source and immutable configuration before creating a target', async t => {
  const selected = await source(t, 'source-lease');
  await assert.rejects(importLegacyCandidate(selected), { code: 'OWNER_ALREADY_RUNNING' });
  await assert.rejects(lstat(selected.stateDirectory), { code: 'ENOENT' });
  await selected.service.close();
  await assert.rejects(importLegacyCandidate({ ...selected, configuration: { ...selected.configuration, world_id: 'foreign-world' } }),
    { code: 'CONFIGURATION_BINDING_MISMATCH' });
  await assert.rejects(lstat(selected.stateDirectory), { code: 'ENOENT' });
  await assert.rejects(importLegacyCandidate({ ...selected, stateDirectory: selected.sourceDirectory }), { code: 'MIGRATION_TARGET_CONFLICT' });
});

for (const mutation of ['checkpoint-mac', 'archive-missing']) {
  test('legacy import ' + mutation + ' fails before candidate publication and preserves source bytes', async t => {
    const selected = await source(t, mutation);
    await call(selected.service, 'outlook_mailbox_settings_get', {}, 'read');
    await selected.service.close();
    const filename = 'mailbox-' + digest(mailbox_id) + '.json';
    if (mutation === 'checkpoint-mac') {
      const path = join(selected.sourceDirectory, filename + '.v5.json');
      const saved = JSON.parse(await readFile(path)); saved.mac = '0'.repeat(64);
      await writeFile(path, JSON.stringify(saved), { mode: 0o600 });
    } else {
      const path = join(selected.sourceDirectory, filename + '.v5.json');
      const saved = JSON.parse(await readFile(path));
      // Retain original archive bytes; move one referenced archive out of lookup.
      const { rename } = await import('node:fs/promises');
      const archive = join(selected.sourceDirectory, filename + '.archive-' + saved.body.archive + '.json');
      await rename(archive, archive + '.retained');
    }
    const before = await manifest(selected.sourceDirectory);
    await assert.rejects(importLegacyCandidate(selected), { code: 'STORAGE_INTEGRITY' });
    assert.deepEqual(await manifest(selected.sourceDirectory), before);
    await assert.rejects(lstat(selected.stateDirectory), { code: 'ENOENT' });
  });
}

test('interrupted candidate is retained and cannot be reseeded or overwritten by retry', async t => {
  const selected = await source(t, 'interrupted');
  await selected.service.close();
  await mkdir(selected.stateDirectory, { mode: 0o700 });
  const incomplete = await open(join(selected.stateDirectory, 'store-v6.sqlite'), 'wx', 0o600);
  await incomplete.writeFile('retained interrupted candidate'); await incomplete.close();
  const lock = await open(join(selected.stateDirectory, 'owner.lock'), 'wx', 0o600); await lock.close();
  const before = await manifest(selected.stateDirectory);
  await assert.rejects(createService(selected), { code: 'STARTUP_INCOMPLETE' });
  assert.deepEqual(await manifest(selected.stateDirectory), before);
  await assert.rejects(importLegacyCandidate(selected), { code: 'EEXIST' });
  assert.deepEqual(await manifest(selected.stateDirectory), before);
  const fresh = { ...selected, stateDirectory: selected.stateDirectory + '-retry' };
  await importLegacyCandidate(fresh);
  const service = await createService(fresh);
  await service.close();
});
