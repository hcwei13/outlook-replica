import assert from 'node:assert/strict';
import test from 'node:test';
import { createOfficeTownOutlookOwner } from './core.mjs';
import { createOfficeTownOutlookOwner as createPreviousOwner } from '../officetown-owner-v0.2/core.mjs';
import { createSyntheticUnifiedConfiguration } from '../unified-mail-actions-local-v0.1/fixture.mjs';
import { OWNER_CONTRACT } from './contract.mjs';
import { LIMITS, UP } from './profile.mjs';

const configuration = () => ({ world_id: 'owner-features-005', ...createSyntheticUnifiedConfiguration() });
const binding = { principal_id: 'ul-principal', task_id: 'features-task', attempt_id: 'features-attempt' };
const recipient = address => ({ emailAddress: { address } });
const json = value => ({ body: { content_type: 'application/json', text: JSON.stringify(value) } });
const content = result => JSON.parse(result.structuredContent.body.data);
const inbound = (effect_id = 'incoming-1') => [
  { effect_id, world_id: 'owner-features-005', tenant_id: 'ul-tenant', principal_id: 'ul-principal',
    mailbox_id: 'ul-mailbox', thread_id: 'features-thread' },
  { subject: 'Immutable received subject', body: { contentType: 'text', content: 'Exact synthetic bytes. 收件' },
    from: recipient('npc-b@example.invalid'), toRecipients: [recipient('mailbox@example.invalid')],
    ccRecipients: [], replyTo: [], receivedDateTime: '2030-01-01T00:00:00.000Z',
    conversationId: 'features-conversation', attachments: [{ '@odata.type': '#microsoft.graph.fileAttachment',
      name: 'exact.bin', contentType: 'application/octet-stream', contentBytes: 'AP8NCg==' }] },
];
const draftPayload = () => ({ subject: 'Draft remains editable', body: { contentType: 'text', content: 'Draft bytes' },
  toRecipients: [recipient('npc-b@example.invalid')], ccRecipients: [], replyTo: [], isRead: false });
function fresh(t, factory = createOfficeTownOutlookOwner, selected = configuration()) {
  const owner = factory(selected);
  t.after(() => owner.close());
  return owner;
}
async function folder(session, displayName, parent) {
  return content(await session.callTool(parent ? 'outlook_folders_create_child' : 'outlook_folders_create_root',
    { ...(parent ? { folder_id: parent } : {}), ...json({ displayName }) }));
}
const moveMessage = (session, message_id, destinationId) => session.callTool('outlook_mail_move', { message_id, ...json({ destinationId }) });
const moveFolder = (session, folder_id, destinationId) => session.callTool('outlook_folders_move', { folder_id, ...json({ destinationId }) });
const update = (session, message_id, patch) => session.callTool('outlook_mail_update', { message_id, ...json(patch) });
async function rejected(owner, action) {
  const before = owner.host.readState();
  await assert.rejects(action(), { code: 'ENVIRONMENT_INCOMPLETE' });
  assert.deepEqual(owner.host.readState(), before);
}
async function recover(t, owner, factory = createOfficeTownOutlookOwner, selected = configuration()) {
  const restored = fresh(t, factory, selected);
  await restored.host.restoreDurable(owner.host.exportDurable());
  assert.deepEqual(restored.host.readState(), owner.host.readState());
  return restored;
}

test('frozen v0.2 reproduces three unsupported boundaries and replays its refusals', async t => {
  const owner = fresh(t, createPreviousOwner), session = owner.openSession(binding);
  const received = owner.host.projectInbound(...inbound());
  const parent = await folder(session, 'Parent'), child = await folder(session, 'Child', parent.id);
  assert.equal(child.parentFolderId, parent.id);
  await rejected(owner, () => update(session, received.message_id, { isRead: true }));
  await rejected(owner, () => moveMessage(session, received.message_id, 'ul-archive'));
  await rejected(owner, () => moveFolder(session, parent.id, 'ul-archive'));
  await recover(t, owner, createPreviousOwner);
});

test('received isRead update preserves immutable message bytes, attachments and identity; draft patches remain', async t => {
  const owner = fresh(t), session = owner.openSession(binding), received = owner.host.projectInbound(...inbound());
  const before = owner.host.readState().mail.state;
  const result = await update(session, received.message_id, { isRead: true });
  assert.equal(result.structuredContent.status, 200);
  const marked = content(result), original = before.messages[0];
  for (const field of Object.keys(original).filter(key => !['isRead', 'changeKey', 'lastModifiedDateTime'].includes(key))) {
    assert.deepEqual(marked[field], original[field]);
  }
  assert.equal(marked.isRead, true);
  assert.notEqual(marked.changeKey, original.changeKey);
  assert.deepEqual(owner.host.readState().mail.state.attachments, before.attachments);
  for (const patch of [{ subject: 'changed' }, { body: { contentType: 'text', content: 'changed' } },
    { toRecipients: [recipient('other@example.invalid')] }, { ccRecipients: [] }, { bccRecipients: [] },
    { replyTo: [] }, { isRead: true, subject: 'mixed' }, { isRead: 'true' }, {}, { importance: 'high' }, { categories: ['x'] }]) {
    await rejected(owner, () => update(session, marked.id, patch));
  }
  assert.equal(content(await update(session, marked.id, { isRead: false })).isRead, false);
  const draft = content(await session.callTool('outlook_mail_create_draft', json(draftPayload())));
  const edited = content(await update(session, draft.id, { subject: 'Changed draft',
    body: { contentType: 'text', content: 'Editable draft' }, toRecipients: [recipient('other@example.invalid')], isRead: true }));
  assert.equal(edited.subject, 'Changed draft');
  assert.equal(edited.toRecipients[0].emailAddress.address, 'other@example.invalid');
  await recover(t, owner);
});

test('received move reparents MIME and exact attachment bytes, fences old IDs, and never resurrects on inbound retry', async t => {
  const owner = fresh(t), session = owner.openSession(binding), args = inbound();
  const receipt = owner.host.projectInbound(...args), before = owner.host.readState().mail.state;
  const result = await moveMessage(session, receipt.message_id, 'ul-archive');
  assert.equal(result.structuredContent.status, 201);
  const moved = content(result), state = owner.host.readState().mail.state;
  assert.notEqual(moved.id, receipt.message_id);
  assert.equal(moved.isDraft, false);
  assert.equal(moved.parentFolderId, 'ul-archive');
  assert.deepEqual(state.attachments.map(item => item.attachment), before.attachments.map(item => item.attachment));
  assert.ok(state.attachments.every(item => item.message_id === moved.id));
  assert.equal(state.mime_metadata[0].message_id, moved.id);
  assert.equal(state.mime_metadata[0].internet_message_id, before.mime_metadata[0].internet_message_id);
  await rejected(owner, () => update(session, receipt.message_id, { isRead: true }));
  const beforeRetry = owner.host.readState();
  assert.deepEqual(owner.host.projectInbound(...args), { ...receipt, duplicate: true });
  assert.deepEqual(owner.host.readState(), beforeRetry);
  await rejected(owner, () => moveMessage(session, moved.id, 'ul-archive'));
  for (const destination of ['ul-root', 'ul-recoverable', 'unknown-folder']) {
    await rejected(owner, () => moveMessage(session, moved.id, destination));
  }
  const restored = await recover(t, owner);
  assert.equal(restored.host.projectInbound(...args).duplicate, true);
});

test('sent message movement updates only live submission links and preserves acceptance snapshots', async t => {
  const owner = fresh(t), session = owner.openSession(binding);
  await session.callTool('outlook_mail_send', json({ message: draftPayload() }));
  const accepted = owner.host.submissions()[0];
  await rejected(owner, () => moveMessage(session, accepted.stored_message_id, 'ul-archive'));
  await rejected(owner, () => update(session, accepted.stored_message_id, { isRead: true }));
  owner.host.advanceSubmission(accepted.submission_id);
  const settled = owner.host.submissions()[0];
  const moved = content(await moveMessage(session, settled.stored_message_id, 'ul-archive'));
  const after = owner.host.submissions()[0];
  assert.equal(after.stored_message_id, moved.id);
  assert.equal(after.storage, 'other');
  assert.deepEqual(after.accepted_message, accepted.accepted_message);
  assert.deepEqual(after.accepted_attachments, accepted.accepted_attachments);
  assert.equal(after.delivery_status, 'unknown');
  assert.equal(content(await update(session, moved.id, { isRead: true })).isRead, true);
  await recover(t, owner);
});

for (const kind of ['reply', 'reply_all', 'forward']) {
  test(`pending ${kind} locks received update/move and ancestor-folder move until settlement`, async t => {
    const owner = fresh(t), session = owner.openSession(binding);
    const parent = await folder(session, 'Pending parent'), child = await folder(session, 'Pending child', parent.id);
    const receipt = owner.host.projectInbound(...inbound());
    const received = content(await moveMessage(session, receipt.message_id, child.id));
    const action = { comment: 'Synthetic action', ...(kind === 'forward' ? { toRecipients: [recipient('npc-c@example.invalid')] } : {}) };
    assert.equal((await session.callTool('outlook_mail_' + kind, { message_id: received.id, ...json(action) })).structuredContent.status, 202);
    await rejected(owner, () => update(session, received.id, { isRead: true }));
    await rejected(owner, () => moveMessage(session, received.id, 'ul-archive'));
    await rejected(owner, () => moveFolder(session, parent.id, 'ul-archive'));
    owner.host.advanceSubmission(owner.host.submissions()[0].submission_id);
    assert.equal(content(await update(session, received.id, { isRead: true })).isRead, true);
    assert.equal(content(await moveFolder(session, parent.id, 'ul-archive')).id, parent.id);
    const moved = content(await moveMessage(session, received.id, 'ul-inbox'));
    assert.notEqual(moved.id, received.id);
    assert.equal(owner.host.submissions()[0].source_message_id, received.id);
    await recover(t, owner);
  });
}

test('nonempty subtree move keeps every folder/message/attachment ID and changes only root parent', async t => {
  const owner = fresh(t), session = owner.openSession(binding);
  const parent = await folder(session, 'Tree'), child = await folder(session, 'Child', parent.id);
  const grandchild = await folder(session, 'Grandchild', child.id), destination = await folder(session, 'Destination');
  const receipt = owner.host.projectInbound(...inbound());
  await moveMessage(session, receipt.message_id, grandchild.id);
  const draft = content(await session.callTool('outlook_mail_create_draft', json(draftPayload())));
  await moveMessage(session, draft.id, parent.id);
  const before = owner.host.readState().mail.state;
  const moved = content(await moveFolder(session, parent.id, destination.id));
  assert.equal(moved.id, parent.id);
  assert.equal(moved.parentFolderId, destination.id);
  assert.equal(moved.childFolderCount, 1);
  const after = owner.host.readState().mail.state;
  assert.deepEqual(after.messages, before.messages);
  assert.deepEqual(after.attachments, before.attachments);
  assert.deepEqual(after.mime_metadata, before.mime_metadata);
  assert.deepEqual(after.folders, before.folders.map(item => item.id === parent.id ? { ...item, parentFolderId: destination.id } : item));
  await rejected(owner, () => session.callTool('outlook_folders_delete', { folder_id: parent.id }));
  await rejected(owner, () => session.callTool('outlook_folders_delete', { folder_id: grandchild.id }));
  await recover(t, owner);
});

test('subtree move refuses cycles, same parent, missing/special destinations, sibling-name collision and special sources', async t => {
  const owner = fresh(t), session = owner.openSession(binding);
  const parent = await folder(session, 'Tree'), child = await folder(session, 'Child', parent.id);
  const destination = await folder(session, 'Destination');
  await folder(session, 'Tree', destination.id);
  for (const destinationId of [parent.id, child.id, 'ul-root', 'missing', 'ul-drafts', 'ul-sent', 'ul-deleted', 'ul-recoverable', destination.id]) {
    await rejected(owner, () => moveFolder(session, parent.id, destinationId));
  }
  for (const id of ['ul-root', 'ul-inbox', 'ul-drafts', 'ul-sent', 'ul-deleted', 'ul-recoverable']) {
    await rejected(owner, () => moveFolder(session, id, 'ul-archive'));
  }
  await recover(t, owner);
});

test('subtree depth is checked for deepest descendant before commit', async t => {
  const owner = fresh(t), session = owner.openSession(binding);
  let destination = await folder(session, 'Deep1');
  for (let depth = 2; depth < LIMITS.folderDepth; depth += 1) destination = await folder(session, `Deep${depth}`, destination.id);
  const parent = await folder(session, 'Tree'), child = await folder(session, 'Leaf', parent.id);
  await rejected(owner, () => moveFolder(session, parent.id, destination.id));
  assert.equal(content(await session.callTool('outlook_folders_get', { folder_id: child.id })).parentFolderId, parent.id);
  await recover(t, owner);
});

test('active upload locks ancestor-folder and draft movement until explicit cancellation', async t => {
  const owner = fresh(t), session = owner.openSession(binding);
  const parent = await folder(session, 'Upload tree'), child = await folder(session, 'Upload child', parent.id);
  const draft = content(await session.callTool('outlook_mail_create_draft', json(draftPayload())));
  const moved = content(await moveMessage(session, draft.id, child.id));
  const created = await session.callTool('outlook_mail_attachment_upload_create', { message_id: moved.id,
    attachment_item: { attachmentType: 'file', name: 'active.bin', size: 4194304 } });
  assert.equal(created.isError, false);
  const { session_handle } = JSON.parse(created.content[0].text);
  await rejected(owner, () => moveFolder(session, parent.id, 'ul-archive'));
  await rejected(owner, () => moveMessage(session, moved.id, 'ul-inbox'));
  await rejected(owner, () => update(session, moved.id, { isRead: true }));
  const resumedOwner = await recover(t, owner), resumed = resumedOwner.openSession(binding);
  await rejected(resumedOwner, () => moveFolder(resumed, parent.id, 'ul-archive'));
  const canceled = await resumed.callTool('outlook_mail_attachment_upload_cancel', { session_handle });
  assert.equal(canceled.isError, false);
  assert.equal(content(await moveFolder(resumed, parent.id, 'ul-archive')).id, parent.id);
  assert.equal(content(await moveMessage(resumed, moved.id, 'ul-inbox')).parentFolderId, 'ul-inbox');
  await recover(t, resumedOwner);
});

test('expired active upload keeps subtree lock until host maintenance', async t => {
  const owner = fresh(t), session = owner.openSession(binding), parent = await folder(session, 'Expiry parent');
  const draft = content(await session.callTool('outlook_mail_create_draft', json(draftPayload())));
  const moved = content(await moveMessage(session, draft.id, parent.id));
  assert.equal((await session.callTool('outlook_mail_attachment_upload_create', { message_id: moved.id,
    attachment_item: { attachmentType: 'file', name: 'expired.bin', size: 4194304 } })).isError, false);
  owner.host.advanceUploadClock(configuration().mail.upload_now + UP.lifetime);
  await rejected(owner, () => moveFolder(session, parent.id, 'ul-archive'));
  owner.host.maintainUploads();
  assert.equal(content(await moveFolder(session, parent.id, 'ul-archive')).id, parent.id);
  await recover(t, owner);
});

test('soft-delete may be moved back but recoverable tombstones cannot be updated or moved', async t => {
  const owner = fresh(t), session = owner.openSession(binding), receipt = owner.host.projectInbound(...inbound());
  await session.callTool('outlook_mail_delete', { message_id: receipt.message_id });
  let message = owner.host.readState().mail.state.messages[0];
  assert.equal(message.parentFolderId, 'ul-deleted');
  message = content(await moveMessage(session, message.id, 'ul-inbox'));
  await session.callTool('outlook_mail_delete', { message_id: message.id });
  message = owner.host.readState().mail.state.messages[0];
  await session.callTool('outlook_mail_delete', { message_id: message.id });
  message = owner.host.readState().mail.state.messages[0];
  assert.equal(message.parentFolderId, 'ul-recoverable');
  await rejected(owner, () => update(session, message.id, { isRead: true }));
  await rejected(owner, () => moveMessage(session, message.id, 'ul-inbox'));
  const before = owner.host.readState();
  assert.equal(owner.host.projectInbound(...inbound()).duplicate, true);
  assert.deepEqual(owner.host.readState(), before);
  await recover(t, owner);
});

test('missing write grant, revoked execution and pre-abort cannot mutate new paths', async t => {
  const selected = configuration(); selected.mail.scopes = ['Mail.Read'];
  const owner = fresh(t, createOfficeTownOutlookOwner, selected), session = owner.openSession(binding);
  const received = owner.host.projectInbound(...inbound());
  await rejected(owner, () => update(session, received.message_id, { isRead: true }));
  await rejected(owner, () => moveMessage(session, received.message_id, 'ul-archive'));
  await rejected(owner, () => moveFolder(session, 'ul-archive', 'ul-inbox'));
  session.close();
  assert.throws(() => update(session, received.message_id, { isRead: true }), { code: 'SESSION_CLOSED' });
  const other = fresh(t), live = other.openSession(binding), id = other.host.projectInbound(...inbound()).message_id;
  const controller = new AbortController(); controller.abort();
  const before = other.host.exportDurable();
  await assert.rejects(live.callTool('outlook_mail_update', { message_id: id, ...json({ isRead: true }) }, { signal: controller.signal }), { code: 'CANCELLED' });
  assert.deepEqual(other.host.exportDurable(), before);
  await recover(t, owner, createOfficeTownOutlookOwner, selected);
});

test('capacity is bounded numeric diagnostics only, detached and readonly during busy/closed states', async t => {
  const owner = fresh(t), initial = owner.host.exportDurable();
  const capacity = owner.host.capacity();
  assert.deepEqual(Object.keys(capacity).sort(), ['busy', 'fenced', 'inbound_effects', 'journal_bytes', 'journal_events']);
  assert.deepEqual(capacity.journal_events, { used: 0, limit: 4096, remaining: 4096 });
  assert.deepEqual(capacity.journal_bytes, { used: 2, limit: 67108864, remaining: 67108862 });
  assert.deepEqual(capacity.inbound_effects, { used: 0, limit: 512, remaining: 512 });
  capacity.journal_events.used = 9999;
  assert.deepEqual(owner.host.exportDurable(), initial);
  assert.equal(owner.host.capacity().journal_events.used, 0);
  const session = owner.openSession(binding);
  owner.host.projectInbound(...inbound());
  const pending = session.callTool('outlook_mail_list', {});
  assert.equal(owner.host.capacity().busy, true);
  assert.equal(owner.host.capacity().fenced, false);
  await pending;
  const checkpoint = owner.host.exportDurable(), diagnostic = owner.host.capacity();
  assert.equal(diagnostic.journal_events.used, checkpoint.journal.length);
  assert.equal(diagnostic.inbound_effects.used, 1);
  assert.equal(diagnostic.inbound_effects.remaining, OWNER_CONTRACT.limits.inbound_effects - 1);
  for (const key of ['journal_events', 'journal_bytes', 'inbound_effects']) {
    assert.ok(Object.values(diagnostic[key]).every(Number.isSafeInteger));
    assert.equal(diagnostic[key].used + diagnostic[key].remaining, diagnostic[key].limit);
  }
  assert.deepEqual(owner.host.exportDurable(), checkpoint);
  const restored = await recover(t, owner);
  assert.equal(restored.host.capacity().journal_events.used, diagnostic.journal_events.used);
  assert.deepEqual(restored.host.capacity().inbound_effects, diagnostic.inbound_effects);
  owner.close();
  assert.equal(owner.host.capacity().fenced, true);
  assert.equal(owner.host.capacity().busy, false);
  assert.equal(owner.host.capacity().journal_events.used, diagnostic.journal_events.used);
});

test('successor does not reinterpret or rename frozen v0.2 replay journals', async t => {
  const previous = fresh(t, createPreviousOwner); previous.openSession(binding);
  const owner = fresh(t), before = owner.host.readState();
  await assert.rejects(owner.host.restoreDurable(previous.host.exportDurable()), { code: 'INVALID_CHECKPOINT' });
  assert.deepEqual(owner.host.readState(), before);
  assert.equal(owner.host.exportDurable().version, 'outlook-officetown-owner-0.3');
});
