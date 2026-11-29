import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import test from 'node:test';
import { createOfficeTownOutlookOwner } from './core.mjs';
import { OWNER_CONTRACT } from './contract.mjs';
import { createSyntheticUnifiedConfiguration } from '../unified-mail-actions-local-v0.1/fixture.mjs';

// Independent successor suite adapted from the frozen predecessor's regression
// cases. Every local import targets this owner; no predecessor test is imported.
// Under 1,000 actions including replay, 64 connections per owner, one 4 MiB upload.
const configuration = () => ({ world_id: 'owner-lab-world', ...createSyntheticUnifiedConfiguration() });
const actual = { principal_id: 'ul-principal', task_id: 'real-task-1', attempt_id: 'real-attempt-1' };
const recipient = address => ({ emailAddress: { address } });
const json = value => ({ body: { content_type: 'application/json', text: JSON.stringify(value) } });
const payload = (subject = 'Synthetic owner test') => ({ subject,
  body: { contentType: 'text', content: 'Exact synthetic bytes.\n第二行' },
  toRecipients: [recipient('npc-b@example.invalid')], ccRecipients: [], replyTo: [], isRead: false });
const content = result => JSON.parse(result.structuredContent.body.data);
const uploadContent = result => JSON.parse(result.content[0].text);
const sha = value => createHash('sha256').update(JSON.stringify(value)).digest('hex');
function resign(value) { const { sha256, ...rest } = value; return { ...rest, sha256: sha(rest) }; }
function fresh(t, selected = configuration()) {
  const owner = createOfficeTownOutlookOwner(selected);
  t.after(() => { try { owner.close(); } catch { /* A deliberately fenced instance is already closed. */ } });
  return owner;
}
function inbound(id = 'effect-1') {
  return [{ effect_id: id, world_id: 'owner-lab-world', tenant_id: 'ul-tenant',
    principal_id: 'ul-principal', mailbox_id: 'ul-mailbox', thread_id: 'thread-1' },
  { subject: 'Incoming exact subject', body: { contentType: 'text', content: 'Incoming bytes.' },
    from: recipient('npc-b@example.invalid'), toRecipients: [recipient('mailbox@example.invalid')],
    ccRecipients: [], replyTo: [], receivedDateTime: '2030-01-01T00:00:00.000Z',
    conversationId: 'conversation-inbound-1', attachments: [] }];
}
async function draft(session, subject) { return content(await session.callTool('outlook_mail_create_draft', json(payload(subject)))); }
async function accepted(owner, session, subject) {
  const result = await session.callTool('outlook_mail_send', json({ message: payload(subject) }));
  assert.equal(result.structuredContent.status, 202);
  return owner.host.submissions().at(-1);
}
async function upload(session, name, args) {
  const result = await session.callTool('outlook_mail_attachment_upload_' + name, args);
  assert.equal(result.isError, false);
  return uploadContent(result);
}
const FOUR = 4194304, CHUNK = 131072;
const chunk = (session_handle, start, byte = 71) => ({ session_handle, start, end: start + CHUNK - 1,
  total: FOUR, content_base64: Buffer.alloc(CHUNK, byte).toString('base64') });

test('catalog has 42 tools, keeps real execution and withholds meetings', t => {
  const owner = fresh(t), session = owner.openSession(actual);
  assert.deepEqual(session.binding, actual);
  assert.equal(owner.openSession({ ...actual }), session);
  const tools = session.listTools().tools;
  assert.equal(tools.length, 42);
  assert.ok(tools.some(tool => tool.name === 'outlook_event_create'));
  assert.equal(tools.some(tool => /meeting/.test(tool.name)), false);
  assert.throws(() => session.callTool('outlook_meeting_invite', {}), { code: 'TOOL_DISABLED' });
  assert.equal(owner.host.readState().uploads.ledgers.connection_issuances, 1);
});

test('mailbox state survives authentic task and attempt turnover', async t => {
  const owner = fresh(t), first = owner.openSession(actual);
  const created = await draft(first);
  first.close();
  assert.throws(() => first.listTools(), { code: 'SESSION_CLOSED' });
  const next = owner.openSession({ ...actual, task_id: 'real-task-2', attempt_id: 'real-attempt-2' });
  assert.equal(content(await next.callTool('outlook_mail_list', {})).value[0].id, created.id);
  assert.throws(() => owner.openSession({ ...actual, principal_id: 'another-principal' }), { code: 'BINDING_MISMATCH' });
  assert.equal(owner.host.readState().uploads.ledgers.connection_issuances, 2);
});

test('settings contacts and personal calendar remain routed under actual task', async t => {
  const owner = fresh(t), session = owner.openSession(actual);
  assert.equal(content(await session.callTool('outlook_contact_list', {})).value.length, 3);
  const settings = content(await session.callTool('outlook_mailbox_settings_get', {}));
  assert.equal(settings.archiveFolder, 'ul-archive');
  const update = await session.callTool('outlook_mailbox_settings_update', json({ timeZone: 'UTC' }));
  assert.equal(update.structuredContent.status, 200);
  assert.deepEqual(content(await session.callTool('outlook_event_list', {})).value, []);
});

test('contacts CRUD and rejected fields preserve state across owner restart', async t => {
  const owner = fresh(t), session = owner.openSession(actual);
  const created = content(await session.callTool('outlook_contact_create', json({ displayName: 'NPC Contact',
    emailAddresses: [{ name: 'primary', address: 'contact@example.invalid' }] })));
  assert.equal(content(await session.callTool('outlook_contact_get', { contact_id: created.id })).displayName, 'NPC Contact');
  await session.callTool('outlook_contact_update', { contact_id: created.id, ...json({ personalNotes: 'Exact notes. 第二行' }) });
  assert.ok(content(await session.callTool('outlook_contact_list', {})).value.some(value => value.id === created.id));
  const before = owner.host.readState();
  await assert.rejects(session.callTool('outlook_contact_update', { contact_id: created.id, ...json({ injected: true }) }),
    { code: 'ENVIRONMENT_INCOMPLETE' });
  assert.deepEqual(owner.host.readState(), before);
  const recovered = fresh(t); await recovered.host.restoreDurable(owner.host.exportDurable());
  const resumed = recovered.openSession(actual);
  assert.equal(content(await resumed.callTool('outlook_contact_get', { contact_id: created.id })).personalNotes, 'Exact notes. 第二行');
  assert.equal((await resumed.callTool('outlook_contact_delete', { contact_id: created.id })).structuredContent.status, 204);
  const deleted = recovered.host.readState();
  await assert.rejects(resumed.callTool('outlook_contact_get', { contact_id: created.id }), { code: 'ENVIRONMENT_INCOMPLETE' });
  assert.deepEqual(recovered.host.readState(), deleted);
});

test('settings changed value persists; unsupported timezone is rejected without mutation', async t => {
  const owner = fresh(t), session = owner.openSession(actual);
  assert.equal(content(await session.callTool('outlook_mailbox_settings_get', {})).dateFormat, 'yyyy-MM-dd');
  assert.equal(content(await session.callTool('outlook_mailbox_settings_update', json({ dateFormat: 'dd/MM/yyyy' }))).dateFormat, 'dd/MM/yyyy');
  const before = owner.host.readState();
  await assert.rejects(session.callTool('outlook_mailbox_settings_update', json({ timeZone: 'Europe/London' })),
    { code: 'ENVIRONMENT_INCOMPLETE' });
  assert.deepEqual(owner.host.readState(), before);
  const recovered = fresh(t); await recovered.host.restoreDurable(owner.host.exportDurable());
  assert.equal(content(await recovered.openSession(actual).callTool('outlook_mailbox_settings_get', {})).dateFormat, 'dd/MM/yyyy');
});

test('folder create rename recovery delete work; special folder delete is refused', async t => {
  const owner = fresh(t), session = owner.openSession(actual);
  const created = content(await session.callTool('outlook_folders_create_root', json({ displayName: 'NPC Folder' })));
  const folderArgs = { folder_id: created.id };
  assert.equal(content(await session.callTool('outlook_folders_get', folderArgs)).displayName, 'NPC Folder');
  assert.equal(content(await session.callTool('outlook_folders_rename', { ...folderArgs, ...json({ displayName: 'Renamed' }) })).displayName, 'Renamed');
  const before = owner.host.readState();
  await assert.rejects(session.callTool('outlook_folders_delete', { folder_id: 'ul-inbox' }), { code: 'ENVIRONMENT_INCOMPLETE' });
  assert.deepEqual(owner.host.readState(), before);
  const recovered = fresh(t); await recovered.host.restoreDurable(owner.host.exportDurable());
  const resumed = recovered.openSession(actual);
  assert.equal(content(await resumed.callTool('outlook_folders_get', folderArgs)).displayName, 'Renamed');
  assert.equal((await resumed.callTool('outlook_folders_delete', folderArgs)).structuredContent.status, 204);
  assert.equal(content(await resumed.callTool('outlook_folders_list_root', {})).value.some(value => value.id === created.id), false);
});

test('personal calendar CRUD recovers; attendee injection is rejected without meetings', async t => {
  const owner = fresh(t), session = owner.openSession(actual);
  const created = content(await session.callTool('outlook_event_create', json({ subject: 'Owner appointment',
    start: { dateTime: '2030-01-01T09:00:00.0000000', timeZone: 'UTC' },
    end: { dateTime: '2030-01-01T10:00:00.0000000', timeZone: 'UTC' } })));
  const eventArgs = { event_id: created.id };
  assert.equal(content(await session.callTool('outlook_event_get', eventArgs)).subject, 'Owner appointment');
  await session.callTool('outlook_event_update', { ...eventArgs, ...json({ subject: 'Updated appointment' }) });
  const before = owner.host.readState();
  await assert.rejects(session.callTool('outlook_event_update', { ...eventArgs, ...json({ attendees: [recipient('npc-b@example.invalid')] }) }),
    { code: 'ENVIRONMENT_INCOMPLETE' });
  assert.deepEqual(owner.host.readState(), before);
  const recovered = fresh(t); await recovered.host.restoreDurable(owner.host.exportDurable());
  const resumed = recovered.openSession(actual);
  assert.equal(content(await resumed.callTool('outlook_event_get', eventArgs)).subject, 'Updated appointment');
  assert.equal((await resumed.callTool('outlook_event_delete', eventArgs)).structuredContent.status, 204);
  assert.deepEqual(content(await resumed.callTool('outlook_event_list', {})).value, []);
});

test('draft attachment exact raw bytes recover; malformed base64 and foreign ownership reject', async t => {
  const owner = fresh(t), session = owner.openSession(actual), selected = await draft(session);
  const bytes = Buffer.from([0, 255, 13, 10, 128]);
  const file = { '@odata.type': '#microsoft.graph.fileAttachment', name: 'bytes.bin',
    contentType: 'application/octet-stream', contentBytes: bytes.toString('base64') };
  const added = content(await session.callTool('outlook_mail_attachment_add', { message_id: selected.id, ...json(file) }));
  const fileArgs = { message_id: selected.id, attachment_id: added.id };
  assert.equal(content(await session.callTool('outlook_mail_attachment_get', fileArgs)).contentBytes, file.contentBytes);
  assert.equal(content(await session.callTool('outlook_mail_attachment_list', { message_id: selected.id })).value.length, 1);
  const raw = (await session.callTool('outlook_mail_attachment_raw', fileArgs)).structuredContent.body;
  assert.deepEqual(Buffer.from(raw.data, raw.encoding), bytes);
  const another = await draft(session, 'Other attachment owner'), before = owner.host.readState();
  await assert.rejects(session.callTool('outlook_mail_attachment_add', { message_id: selected.id, ...json({ ...file, contentBytes: '!!!!' }) }),
    { code: 'ENVIRONMENT_INCOMPLETE' });
  await assert.rejects(session.callTool('outlook_mail_attachment_get', { ...fileArgs, message_id: another.id }),
    { code: 'ENVIRONMENT_INCOMPLETE' });
  assert.deepEqual(owner.host.readState(), before);
  const recovered = fresh(t); await recovered.host.restoreDurable(owner.host.exportDurable());
  const resumed = recovered.openSession(actual);
  const restored = (await resumed.callTool('outlook_mail_attachment_raw', fileArgs)).structuredContent.body;
  assert.deepEqual(Buffer.from(restored.data, restored.encoding), bytes);
  assert.equal((await resumed.callTool('outlook_mail_attachment_delete', fileArgs)).structuredContent.status, 204);
  assert.deepEqual(content(await resumed.callTool('outlook_mail_attachment_list', { message_id: selected.id })).value, []);
});

test('send acceptance is not delivery; native advance materializes Sent Items once', async t => {
  const owner = fresh(t), session = owner.openSession(actual);
  const submission = await accepted(owner, session);
  assert.equal(submission.stage, 'accepted');
  assert.equal(owner.host.readState().mail.state.messages.filter(message => message.parentFolderId === 'ul-sent').length, 0);
  assert.equal(owner.host.readState().mail.state.messages[0].isDraft, true);
  assert.deepEqual(submission.payload.body, payload().body);
  owner.host.advanceSubmission(submission.submission_id);
  const after = owner.host.readState().mail;
  assert.equal(after.state.messages.length, 1);
  assert.equal(after.state.messages[0].parentFolderId, 'ul-sent');
  assert.equal(after.state.messages[0].conversationId, submission.payload.conversationId);
  assert.notEqual(after.state.submissions[0].delivery_status, 'delivered');
  owner.host.advanceSubmission(submission.submission_id);
  assert.deepEqual(owner.host.readState().mail, after);
});

test('reply, reply-all and forward preserve accepted body, recipients and conversation', async t => {
  const owner = fresh(t), session = owner.openSession(actual);
  const source = owner.host.projectInbound(...inbound());
  for (const action of ['reply', 'reply_all', 'forward']) {
    const body = action === 'forward' ? { comment: action, toRecipients: [recipient('forward@example.invalid')] } : { comment: action };
    assert.equal((await session.callTool('outlook_mail_' + action, { message_id: source.message_id, ...json(body) })).structuredContent.status, 202);
    const selected = owner.host.submissions().at(-1);
    assert.deepEqual(selected.payload.body, { contentType: 'text', content: action });
    assert.deepEqual(selected.payload.toRecipients, [recipient(action === 'forward' ? 'forward@example.invalid' : 'npc-b@example.invalid')]);
    owner.host.advanceSubmission(selected.submission_id);
    const sent = owner.host.readState().mail.state.messages.filter(message => message.parentFolderId === 'ul-sent').at(-1);
    assert.equal(sent.conversationId, selected.payload.conversationId);
    assert.equal(sent.subject, selected.payload.subject);
    assert.deepEqual(sent.body, selected.payload.body);
  }
});

test('projected inbound explicit GET reads exact body without ACK; reply completes two-owner roundtrip', async t => {
  const secondConfig = configuration();
  secondConfig.binding = { ...secondConfig.binding, principal_id: 'npc-b' };
  const secondDomain = { principal_id: 'npc-b', tenant_id: 'ul-tenant', mailbox_id: 'npc-b-mailbox' };
  secondConfig.contacts.seed.binding = { ...secondDomain };
  secondConfig.settings.seed.binding = { ...secondDomain };
  secondConfig.calendar.seed.binding = { ...secondDomain, calendar_id: 'npc-b-calendar' };
  const secondSeed = JSON.parse(secondConfig.mail.seed_json);
  secondSeed.mailbox_from = recipient('npc-b@example.invalid');
  secondConfig.mail.seed_json = JSON.stringify(secondSeed);
  const sender = fresh(t), receiver = fresh(t, secondConfig);
  const sending = sender.openSession(actual);
  const receiving = receiver.openSession({ ...actual, principal_id: 'npc-b', task_id: 'npc-b-task' });
  function project(target, submission, effect_id) {
    const fields = ['subject', 'body', 'from', 'toRecipients', 'ccRecipients', 'replyTo', 'conversationId', 'attachments'];
    const message = { ...Object.fromEntries(fields.map(key => [key, submission.payload[key]])),
      receivedDateTime: '2030-01-01T00:00:00.000Z' };
    return target.host.projectInbound({ effect_id, world_id: 'owner-lab-world',
      ...target.domainBinding, thread_id: 'roundtrip-thread' }, message);
  }
  const readArgs = message_id => ({ message_id, query: '$select=id,body,subject,isRead,conversationId',
    headers: [{ name: 'Prefer', value: 'outlook.body-content-type="text"' }] });
  const outgoing = await accepted(sender, sending, 'Roundtrip subject');
  sender.host.advanceSubmission(outgoing.submission_id);
  const incoming = project(receiver, outgoing, 'owner-roundtrip-inbound');
  const beforeRead = receiver.host.readState();
  assert.ok(content(await receiving.callTool('outlook_mail_list', {})).value.some(value => value.id === incoming.message_id));
  const read = content(await receiving.callTool('outlook_mail_get', readArgs(incoming.message_id)));
  assert.deepEqual(read.body, outgoing.payload.body);
  assert.equal(read.conversationId, outgoing.payload.conversationId);
  assert.equal(read.isRead, false);
  assert.deepEqual(receiver.host.readState(), beforeRead);
  for (const args of [{ message_id: incoming.message_id },
    { message_id: incoming.message_id, query: '$select=id,body' }]) {
    await assert.rejects(receiving.callTool('outlook_mail_get', args), { code: 'ENVIRONMENT_INCOMPLETE' });
  }
  await assert.rejects(receiving.callTool('outlook_mail_move', { message_id: incoming.message_id,
    ...json({ destinationId: 'unknown-folder' }) }), { code: 'ENVIRONMENT_INCOMPLETE' });
  await assert.rejects(receiving.callTool('outlook_mail_update', { message_id: incoming.message_id,
    ...json({ subject: 'Received subject is immutable' }) }), { code: 'ENVIRONMENT_INCOMPLETE' });
  assert.deepEqual(receiver.host.readState(), beforeRead);
  assert.equal((await receiving.callTool('outlook_mail_reply', { message_id: incoming.message_id,
    ...json({ comment: 'Exact roundtrip reply. 收到。' }) })).structuredContent.status, 202);
  const reply = receiver.host.submissions().at(-1);
  assert.deepEqual(reply.payload.toRecipients, [recipient('mailbox@example.invalid')]);
  receiver.host.advanceSubmission(reply.submission_id);
  const returned = project(sender, reply, 'owner-roundtrip-reply');
  const replyRead = content(await sending.callTool('outlook_mail_get', readArgs(returned.message_id)));
  assert.deepEqual(replyRead.body, { contentType: 'text', content: 'Exact roundtrip reply. 收到。' });
  assert.equal(replyRead.conversationId, outgoing.payload.conversationId);
  assert.equal(replyRead.isRead, false);
  assert.notEqual(sender.host.submissions()[0].delivery_status, 'delivered');
});

test('inbound effect duplicate is a no-op, conflicting payload is rejected', t => {
  const owner = fresh(t), args = inbound();
  const first = owner.host.projectInbound(...args), before = owner.host.readState();
  assert.deepEqual(owner.host.projectInbound(...args), { ...first, duplicate: true });
  assert.deepEqual(owner.host.readState(), before);
  assert.throws(() => owner.host.projectInbound(args[0], { ...args[1], subject: 'conflict' }));
  assert.deepEqual(owner.host.readState(), before);
});

test('inbound retry after deletion never resurrects; draft moves preserve mailbox state', async t => {
  const owner = fresh(t), session = owner.openSession(actual), args = inbound();
  const first = owner.host.projectInbound(...args);
  await session.callTool('outlook_mail_delete', { message_id: first.message_id });
  const selected = await draft(session);
  const moved = content(await session.callTool('outlook_mail_move', { message_id: selected.id, ...json({ destinationId: 'ul-archive' }) }));
  assert.equal(moved.parentFolderId, 'ul-archive');
  const before = owner.host.readState();
  assert.equal(owner.host.projectInbound(...args).duplicate, true);
  assert.deepEqual(owner.host.readState(), before);
  assert.equal(before.mail.state.messages.filter(message => message.parentFolderId === 'ul-inbox').length, 0);
});

test('inbound world tenant principal and mailbox mismatch cannot mutate', t => {
  const owner = fresh(t), [effect, message] = inbound(), before = owner.host.readState();
  for (const key of ['world_id', 'tenant_id', 'principal_id', 'mailbox_id']) {
    assert.throws(() => owner.host.projectInbound({ ...effect, [key]: 'another-identity' }, message));
    assert.deepEqual(owner.host.readState(), before);
  }
});

test('inbound attachment stores exact bytes; over 64 KiB is rejected before mutation', t => {
  const owner = fresh(t), [effect, message] = inbound();
  const file = { '@odata.type': '#microsoft.graph.fileAttachment', name: 'bytes.bin',
    contentType: 'application/octet-stream', contentBytes: Buffer.from([0, 255, 13, 10, 128]).toString('base64') };
  owner.host.projectInbound(effect, { ...message, attachments: [file] });
  const before = owner.host.readState();
  assert.equal(before.mail.state.attachments[0].attachment.contentBytes, file.contentBytes);
  assert.throws(() => owner.host.projectInbound({ ...effect, effect_id: 'oversized' },
    { ...message, attachments: [{ ...file, contentBytes: Buffer.alloc(65537).toString('base64') }] }));
  assert.deepEqual(owner.host.readState(), before);
});

test('incremental inbound preserves pending submissions and active upload handles', async t => {
  const owner = fresh(t), session = owner.openSession(actual);
  const selected = await draft(session), pending = await accepted(owner, session);
  const handle = (await upload(session, 'create', { message_id: selected.id,
    attachment_item: { attachmentType: 'file', name: 'large.bin', size: FOUR } })).session_handle;
  owner.host.projectInbound(...inbound());
  assert.equal(owner.host.submissions()[0].submission_id, pending.submission_id);
  assert.equal((await upload(session, 'chunk', chunk(handle, 0))).next_offset, CHUNK);
});

test('durable replay restores state and exact active task without extra connection', async t => {
  const owner = fresh(t), session = owner.openSession(actual);
  await draft(session); owner.host.projectInbound(...inbound());
  const state = owner.host.readState(), checkpoint = owner.host.exportDurable();
  const recovered = fresh(t);
  const receipt = await recovered.host.restoreDurable(checkpoint);
  assert.deepEqual(receipt.active_bindings, [actual]);
  assert.deepEqual(recovered.host.readState(), state);
  assert.deepEqual(recovered.host.exportDurable(), checkpoint);
  const resumed = recovered.openSession(actual);
  assert.equal(recovered.host.readState().uploads.ledgers.connection_issuances, 1);
  assert.equal(content(await resumed.callTool('outlook_mail_list', {})).value.length, 2);
});

test('upload bytes and connection-scoped handle survive durable restart', async t => {
  const owner = fresh(t), session = owner.openSession(actual), selected = await draft(session);
  const handle = (await upload(session, 'create', { message_id: selected.id,
    attachment_item: { attachmentType: 'file', name: 'persist.bin', size: FOUR } })).session_handle;
  await upload(session, 'chunk', chunk(handle, 0));
  const checkpoint = owner.host.exportDurable(), recovered = fresh(t);
  await recovered.host.restoreDurable(checkpoint);
  const resumed = recovered.openSession(actual);
  assert.equal((await upload(resumed, 'chunk', chunk(handle, CHUNK))).next_offset, CHUNK * 2);
  const other = recovered.openSession({ ...actual, task_id: 'another-real-task' });
  assert.equal((await other.callTool('outlook_mail_attachment_upload_chunk', chunk(handle, CHUNK * 2))).isError, true);
  assert.equal((await resumed.callTool('outlook_mail_attachment_upload_chunk', chunk(handle, 0, 99))).isError, true);
  for (let index = 2; index < 32; index += 1) {
    const result = await upload(resumed, 'chunk', chunk(handle, index * CHUNK));
    assert.equal(result.kind, index === 31 ? 'completed' : 'progress');
  }
  assert.equal((await resumed.callTool('outlook_mail_send_draft', { message_id: selected.id })).structuredContent.status, 202);
  const stored = recovered.host.submissions()[0].payload.attachments[0];
  assert.equal(stored.contentBytes, Buffer.alloc(FOUR, 71).toString('base64'));
});

test('predispatch cancellation has no journal or mailbox effect; overlapping call rejects busy', async t => {
  const owner = fresh(t), session = owner.openSession(actual), before = owner.host.exportDurable();
  const controller = new AbortController(); controller.abort();
  await assert.rejects(session.callTool('outlook_mail_list', {}, { signal: controller.signal }), { code: 'CANCELLED' });
  assert.deepEqual(owner.host.exportDurable(), before);
  const first = session.callTool('outlook_mail_list', {});
  await assert.rejects(session.callTool('outlook_mail_list', {}), { code: 'OWNER_BUSY' });
  await first;
});

test('checkpoint checksum and configuration mismatch reject without publishing candidate', async t => {
  const owner = fresh(t); owner.openSession(actual);
  const checkpoint = owner.host.exportDurable(), recovered = fresh(t), before = recovered.host.readState();
  await assert.rejects(recovered.host.restoreDurable({ ...checkpoint, entropy: 'f'.repeat(64) }), { code: 'INVALID_CHECKPOINT' });
  await assert.rejects(recovered.host.restoreDurable(resign({ ...checkpoint, configuration_sha256: '0'.repeat(64) })), { code: 'INVALID_CHECKPOINT' });
  assert.deepEqual(recovered.host.readState(), before);
  await recovered.host.restoreDurable(checkpoint);
  assert.deepEqual(recovered.host.readState(), owner.host.readState());
});

test('replay divergence rejects atomically and leaves pristine owner usable', async t => {
  const owner = fresh(t); owner.openSession(actual);
  const checkpoint = owner.host.exportDurable(), corrupt = structuredClone(checkpoint);
  corrupt.journal[0].outcome_sha256 = 'f'.repeat(64);
  const recovered = fresh(t), before = recovered.host.readState();
  await assert.rejects(recovered.host.restoreDurable(resign(corrupt)), { code: 'REPLAY_DIVERGENCE' });
  assert.deepEqual(recovered.host.readState(), before);
  await recovered.host.restoreDurable(checkpoint);
});

test('restore is startup-only and cannot roll back a used or already-restored owner', async t => {
  const owner = fresh(t), checkpoint = owner.host.exportDurable();
  await draft(owner.openSession(actual));
  const before = owner.host.readState();
  await assert.rejects(owner.host.restoreDurable(checkpoint), { code: 'RESTORE_REQUIRES_PRISTINE_OWNER' });
  assert.deepEqual(owner.host.readState(), before);
  const recovered = fresh(t);
  await recovered.host.restoreDurable(checkpoint);
  await assert.rejects(recovered.host.restoreDurable(checkpoint), { code: 'RESTORE_REQUIRES_PRISTINE_OWNER' });
});

test('advance content cannot replace trusted submission identifier', async t => {
  const owner = fresh(t), session = owner.openSession(actual);
  const first = await accepted(owner, session, 'first'), second = await accepted(owner, session, 'second');
  const before = owner.host.readState();
  assert.throws(() => owner.host.advanceSubmission(first.submission_id, { submission_id: second.submission_id }), { code: 'INVALID_ARGUMENTS' });
  assert.deepEqual(owner.host.readState(), before);
});

test('checkpoint event fields are closed, even when outer checksum is recomputed', async t => {
  const owner = fresh(t); owner.openSession(actual);
  const checkpoint = owner.host.exportDurable();
  checkpoint.journal[0].event.unrecognized = true;
  const recovered = fresh(t);
  await assert.rejects(recovered.host.restoreDurable(resign(checkpoint)), { code: 'INVALID_CHECKPOINT' });
});

test('native connection lifetime quota is not reset by close or durable recovery', async t => {
  const owner = fresh(t);
  for (let index = 0; index < 64; index += 1) owner.openSession({ ...actual, task_id: 'quota-' + index }).close();
  assert.equal(owner.host.readState().uploads.ledgers.connection_issuances, 64);
  assert.throws(() => owner.openSession({ ...actual, task_id: 'quota-overflow' }));
  const recovered = fresh(t);
  await recovered.host.restoreDurable(owner.host.exportDurable());
  assert.equal(recovered.host.readState().uploads.ledgers.connection_issuances, 64);
  assert.throws(() => recovered.openSession({ ...actual, task_id: 'quota-overflow-again' }));
});

test('checkpoint descriptor validation never invokes accessor or proxy traps', async t => {
  const owner = fresh(t); let invoked = 0;
  const getter = Object.defineProperty({}, 'version', { enumerable: true, get() { invoked += 1; return OWNER_CONTRACT.version; } });
  const proxy = new Proxy({}, { ownKeys() { invoked += 1; return []; } });
  await assert.rejects(owner.host.restoreDurable(getter));
  await assert.rejects(owner.host.restoreDurable(proxy));
  assert.equal(invoked, 0);
});

test('close fences old sessions; a checkpoint captured beforehand still recovers', async t => {
  const owner = fresh(t), session = owner.openSession(actual);
  await draft(session);
  const checkpoint = owner.host.exportDurable();
  owner.close();
  assert.throws(() => session.listTools(), { code: 'SESSION_CLOSED' });
  assert.throws(() => owner.host.readState(), { code: 'OWNER_FENCED' });
  const recovered = fresh(t); await recovered.host.restoreDurable(checkpoint);
  assert.equal(content(await recovered.openSession(actual).callTool('outlook_mail_list', {})).value.length, 1);
});

test('owned contract arrays and quotas cannot be mutated by importers', () => {
  assert.throws(() => { OWNER_CONTRACT.configuration.push('injected'); }, TypeError);
  assert.throws(() => { OWNER_CONTRACT.limits.journal_events = 1; }, TypeError);
});
