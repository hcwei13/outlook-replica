import assert from 'node:assert/strict';
import test from 'node:test';
import { createOfficeTownOutlookOwner } from './core.mjs';
import { OWNER_CONTRACT } from './contract.mjs';
import { LIMITS, PROFILE } from './profile.mjs';
import { LIMITS as PREVIOUS_LIMITS } from '../officetown-owner-v0.1/profile.mjs';
import { createOfficeTownOutlookOwner as createPreviousOwner } from '../officetown-owner-v0.1/core.mjs';
import { createSyntheticUnifiedConfiguration } from '../unified-mail-actions-local-v0.1/fixture.mjs';

// Successor-specific tests, bounded synthetic bytes only. No predecessor test
// module, network transport, real account, or historical runner is imported.
const configuration = () => ({ world_id: 'owner-wire-lab', ...createSyntheticUnifiedConfiguration() });
const binding = { principal_id: 'ul-principal', task_id: 'wire-task', attempt_id: 'wire-attempt' };
const json = value => ({ body: { content_type: 'application/json', text: JSON.stringify(value) } });
const file = (byte, size = 65536) => ({ '@odata.type': '#microsoft.graph.fileAttachment',
  name: `file-${byte}.bin`, contentType: 'application/octet-stream', isInline: false,
  contentBytes: Buffer.alloc(size, byte).toString('base64') });
const message = () => ({ subject: 'Successor wire contract',
  body: { contentType: 'text', content: 'Exact synthetic bytes. 第二行' },
  toRecipients: [{ emailAddress: { address: 'npc-b@example.invalid' } }],
  ccRecipients: [], replyTo: [], isRead: false });
function fresh(t, selected = configuration()) {
  const owner = createOfficeTownOutlookOwner(selected);
  t.after(() => owner.close());
  return owner;
}
function utf8Boundary(bytes) {
  const value = '界'.repeat(Math.floor(bytes / 3)) + 'a'.repeat(bytes % 3);
  assert.equal(Buffer.byteLength(value), bytes);
  return value;
}

test('inherited create/send wire limits remain; successor profile and durable identity are independent', () => {
  const { createRequestBytes, ...unchanged } = LIMITS;
  const { createRequestBytes: previous, ...oldUnchanged } = PREVIOUS_LIMITS;
  assert.equal(previous, 131072);
  assert.equal(createRequestBytes, 524288);
  assert.deepEqual(unchanged, oldUnchanged);
  assert.equal(PROFILE.version, '0.3');
  assert.equal(OWNER_CONTRACT.version, 'outlook-officetown-owner-0.3');
  assert.ok(Object.isFrozen(LIMITS));
});

for (const directSend of [false, true]) {
  test(`${directSend ? 'direct send' : 'create draft'} accepts two 64KiB files and restores exact bytes`, async t => {
    const owner = fresh(t), session = owner.openSession(binding);
    assert.equal(session.listTools().tools.length, 42);
    const selected = { ...message(), attachments: [file(71), file(147)] };
    const args = json(directSend ? { message: selected } : selected);
    assert.ok(Buffer.byteLength(args.body.text) > PREVIOUS_LIMITS.createRequestBytes);
    assert.ok(Buffer.byteLength(args.body.text) < LIMITS.createRequestBytes);
    const result = await session.callTool(directSend ? 'outlook_mail_send' : 'outlook_mail_create_draft', args);
    assert.equal(result.structuredContent.status, directSend ? 202 : 201);
    const before = owner.host.readState();
    assert.deepEqual(before.mail.state.attachments.map(item => item.attachment.contentBytes), selected.attachments.map(item => item.contentBytes));
    if (directSend) {
      assert.deepEqual(owner.host.submissions()[0].payload.attachments.map(item => item.contentBytes),
        selected.attachments.map(item => item.contentBytes));
      assert.notEqual(owner.host.submissions()[0].delivery_status, 'delivered');
    }
    const recovered = fresh(t);
    await recovered.host.restoreDurable(owner.host.exportDurable());
    assert.deepEqual(recovered.host.readState(), before);
    assert.equal(recovered.openSession(binding).listTools().tools.length, 42);
    assert.deepEqual(recovered.host.submissions(), owner.host.submissions());
  });

  test(`${directSend ? 'direct send' : 'create draft'} raw wire boundary is inclusive and overflow does not mutate`, async t => {
    const owner = fresh(t), session = owner.openSession(binding);
    const args = json(directSend ? { message: message() } : message());
    args.body.text += ' '.repeat(LIMITS.createRequestBytes - Buffer.byteLength(args.body.text));
    assert.equal(Buffer.byteLength(args.body.text), LIMITS.createRequestBytes);
    const name = directSend ? 'outlook_mail_send' : 'outlook_mail_create_draft';
    assert.equal((await session.callTool(name, args)).structuredContent.status, directSend ? 202 : 201);
    const before = owner.host.readState();
    const overflow = { body: { ...args.body, text: args.body.text + ' ' } };
    await assert.rejects(session.callTool(name, overflow), { code: 'ENVIRONMENT_INCOMPLETE' });
    assert.deepEqual(owner.host.readState(), before);
    const recovered = fresh(t);
    await recovered.host.restoreDurable(owner.host.exportDurable());
    assert.deepEqual(recovered.host.readState(), before);
  });
}

const fieldBoundaries = [
  { field: 'subject', bytes: LIMITS.subjectBytes,
    set: (selected, value) => { selected.subject = value; },
    read: (state, selected) => state.messages.find(item => item.subject === selected.subject).subject },
  { field: 'body', bytes: LIMITS.bodyBytes,
    set: (selected, value) => { selected.body.content = value; },
    read: (state, selected) => state.messages.find(item => item.subject === selected.subject).body.content },
  { field: 'attachment name', bytes: LIMITS.nameBytes,
    set: (selected, value) => { selected.attachments = [{ ...file(71, 1), name: value }]; },
    read: state => state.attachments[0].attachment.name },
  { field: 'attachment contentType', bytes: LIMITS.contentTypeBytes,
    // MIME tokens are ASCII-only even though their limit is measured in UTF-8 bytes.
    value: 'a/' + 'b'.repeat(LIMITS.contentTypeBytes - 2),
    set: (selected, value) => { selected.attachments = [{ ...file(71, 1), contentType: value }]; },
    read: state => state.attachments[0].attachment.contentType },
];

for (const directSend of [false, true]) {
  for (const boundary of fieldBoundaries) {
    test(`${directSend ? 'direct send' : 'create draft'} ${boundary.field} byte boundary is inclusive and +1 is refused`, async t => {
      const owner = fresh(t), session = owner.openSession(binding);
      const exact = boundary.value ?? utf8Boundary(boundary.bytes);
      assert.equal(Buffer.byteLength(exact), boundary.bytes);
      const selected = message();
      boundary.set(selected, exact);
      const name = directSend ? 'outlook_mail_send' : 'outlook_mail_create_draft';
      const args = value => json(directSend ? { message: value } : value);
      assert.equal((await session.callTool(name, args(selected))).structuredContent.status, directSend ? 202 : 201);
      const before = owner.host.readState();
      assert.equal(boundary.read(before.mail.state, selected), exact);
      const overflow = message();
      boundary.set(overflow, exact + 'x');
      await assert.rejects(session.callTool(name, args(overflow)), { code: 'ENVIRONMENT_INCOMPLETE' });
      assert.deepEqual(owner.host.readState(), before);
      const recovered = fresh(t);
      await recovered.host.restoreDurable(owner.host.exportDurable());
      assert.deepEqual(recovered.host.readState(), before);
    });
  }

  test(`${directSend ? 'direct send' : 'create draft'} refuses malformed and duplicate-key JSON without mutation`, async t => {
    const owner = fresh(t), session = owner.openSession(binding);
    const before = owner.host.readState();
    const source = JSON.stringify(directSend ? { message: message() } : message());
    const invalid = [
      source.slice(0, -1),
      source.replace('"subject":', '"subject":"duplicate","subject":'),
      source.replace('"subject":', '"subj\\u0065ct":"duplicate","subject":'),
      source.replace('"content":', '"cont\\u0065nt":"duplicate","content":'),
    ];
    for (const text of invalid) {
      await assert.rejects(session.callTool(directSend ? 'outlook_mail_send' : 'outlook_mail_create_draft', {
        body: { content_type: 'application/json', text },
      }), { code: 'ENVIRONMENT_INCOMPLETE' });
      assert.deepEqual(owner.host.readState(), before);
    }
    const recovered = fresh(t);
    await recovered.host.restoreDurable(owner.host.exportDurable());
    assert.deepEqual(recovered.host.readState(), before);
  });
}

test('wider JSON envelope keeps decoded, canonical base64 and metadata checks strict', async t => {
  const owner = fresh(t), session = owner.openSession(binding);
  const before = owner.host.readState();
  const invalidFiles = [
    { ...file(71), name: 'control\nname' },
    { ...file(71), contentType: 'not a MIME type' },
    { ...file(71), contentType: 'text/界' },
    { ...file(71), isInline: 'false' },
    { ...file(71), contentId: 'control\u0000id' },
    { ...file(71), unrecognized: true },
    { ...file(71), contentBytes: '!!!!' },
    file(71, 65537),
  ];
  for (const invalid of invalidFiles) {
    await assert.rejects(session.callTool('outlook_mail_send', json({
      message: { ...message(), attachments: [file(147), invalid] },
    })), { code: 'ENVIRONMENT_INCOMPLETE' });
    assert.deepEqual(owner.host.readState(), before);
  }
  await assert.rejects(session.callTool('outlook_mail_create_draft', json({ ...message(),
    attachments: Array.from({ length: 9 }, (_, index) => file(index, 1)),
  })), { code: 'ENVIRONMENT_INCOMPLETE' });
  assert.deepEqual(owner.host.readState(), before);
  const recovered = fresh(t);
  await recovered.host.restoreDurable(owner.host.exportDurable());
  assert.deepEqual(recovered.host.readState(), before);
});

test('wire capacity does not grant Mail.Send', async t => {
  const selected = configuration();
  selected.mail.scopes = ['Mail.ReadWrite'];
  const owner = fresh(t, selected), session = owner.openSession(binding);
  const before = owner.host.readState();
  await assert.rejects(session.callTool('outlook_mail_send', json({ message: {
    ...message(), attachments: [file(71), file(147)],
  } })), { code: 'ENVIRONMENT_INCOMPLETE' });
  assert.deepEqual(owner.host.readState(), before);
});

test('successor refuses legacy durable identity without mutating its pristine state', async t => {
  const selected = configuration();
  const legacy = createPreviousOwner(selected);
  t.after(() => legacy.close());
  legacy.openSession(binding);
  const owner = fresh(t, selected), before = owner.host.readState();
  await assert.rejects(owner.host.restoreDurable(legacy.host.exportDurable()), { code: 'INVALID_CHECKPOINT' });
  assert.deepEqual(owner.host.readState(), before);
  const ownCheckpoint = owner.host.exportDurable();
  await owner.host.restoreDurable(ownCheckpoint);
  assert.deepEqual(owner.host.readState(), before);
});
