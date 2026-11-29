import assert from 'node:assert/strict';
import { createHash, createHmac } from 'node:crypto';
import { mkdir, mkdtemp, readFile, readdir, rename, writeFile } from 'node:fs/promises';
import { join, resolve } from 'node:path';
import test from 'node:test';
import { createOfficeTownOutlookOwner as createOwner1 } from '../officetown-owner-v0.1/core.mjs';
import { createOfficeTownOutlookOwner as createOwner2 } from '../officetown-owner-v0.2/core.mjs';
import { createService } from './core.mjs';
import { createLabConfiguration } from './fixture.mjs';
import { canonical, digest } from './protocol.mjs';

const evidence = process.env.OUTLOOK_SERVICE_EVIDENCE_DIRECTORY;
assert.ok(evidence, 'Fresh lab evidence is required.');
await mkdir(evidence, { recursive: true, mode: 0o700 });
const run = await mkdtemp(join(resolve(evidence), 'mixed-version-tests-'));
const bounded = { timeout: 30000 };
const filename = mailbox => 'mailbox-' + digest(mailbox) + '.json';
const binding = npc => ({ principal_id: npc, task_id: 'mixed-version', attempt_id: 'one' });
let sequence = 0;
const request = (service, method, params) => service.request({ id: String(++sequence), method, params });
const json = value => ({ body: { content_type: 'application/json', text: JSON.stringify(value) } });
const draft = { subject: 'Mixed version fixture', body: { contentType: 'text', content: 'Preserve exact native history.' },
  toRecipients: [{ emailAddress: { address: 'npc-c@lab.invalid' } }], ccRecipients: [], replyTo: [], isRead: false };
const large = { ...draft, attachments: [71, 147].map(byte => ({ '@odata.type': '#microsoft.graph.fileAttachment',
  name: `file-${byte}.bin`, contentType: 'application/octet-stream', contentBytes: Buffer.alloc(65536, byte).toString('base64') })) };

async function setup(name, npcs = ['npc-a', 'npc-b']) {
  const selected = { configuration: createLabConfiguration({ npcs }), stateDirectory: join(run, name) };
  const service = await createService(selected);
  await service.close();
  return selected;
}
async function contents(directory) {
  return Object.fromEntries(await Promise.all((await readdir(directory)).filter(name => name !== 'owner.lock')
    .map(async name => [name, await readFile(join(directory, name), 'utf8')])));
}
async function signed(selected, mailbox, edit) {
  const path = join(selected.stateDirectory, filename(mailbox));
  const saved = JSON.parse(await readFile(path, 'utf8'));
  edit(saved.document);
  const { key } = JSON.parse(await readFile(join(selected.stateDirectory, 'checkpoint-key.json'), 'utf8'));
  saved.mac = createHmac('sha256', Buffer.from(key, 'hex')).update(canonical(saved.document)).digest('hex');
  await writeFile(path, JSON.stringify(saved), { mode: 0o600 });
}

test('one service restores actual v0.1/v0.2/v0.3 histories and preserves each version through mutation/restart', bounded, async t => {
  const selected = await setup('mixed-three-versions', ['npc-a', 'npc-b', 'npc-c']);
  const expectedStates = new Map();
  for (const [index, factory] of [createOwner1, createOwner2].entries()) {
    const definition = selected.configuration.mailboxes[index];
    const owner = factory(definition.configuration);
    try {
      const session = owner.openSession(binding(definition.npc_id));
      await session.callTool('outlook_mail_create_draft', json(draft));
      if (index === 0) {
        // A genuine old-profile rejected event, not a relabelled new journal.
        await assert.rejects(session.callTool('outlook_mail_create_draft', json(large)));
      } else {
        const accepted = await session.callTool('outlook_mail_create_draft', json(large));
        assert.equal(accepted.structuredContent.status, 201);
      }
      const durable = owner.host.exportDurable();
      assert.equal(durable.version, `outlook-officetown-owner-0.${index + 1}`);
      expectedStates.set(definition.mailbox_id, owner.host.readState());
      await signed(selected, definition.mailbox_id, document => { document.durable = durable; });
    } finally { owner.close(); }
  }
  const before = await contents(selected.stateDirectory);
  const service = await createService(selected);
  t.after(() => service.close());
  for (const [mailbox_id, state] of expectedStates) {
    assert.deepEqual(await request(service, 'read_state', { mailbox_id }), state);
  }
  for (const [index, definition] of selected.configuration.mailboxes.entries()) {
    const info = await request(service, 'capacity', { mailbox_id: definition.mailbox_id });
    assert.equal(info.owner_version, `outlook-officetown-owner-0.${index + 1}`);
    if (index < 2) assert.equal(info.native, null, 'Legacy counters are explicitly unavailable.');
    else assert.equal(info.native.journal_events.used, 0);
  }
  assert.deepEqual(await contents(selected.stateDirectory), before, 'Startup and diagnostics must not rewrite old files.');
  for (const definition of selected.configuration.mailboxes) {
    const result = await request(service, 'call_tool', { mailbox_id: definition.mailbox_id,
      binding: binding(definition.npc_id), name: 'outlook_mail_create_draft', arguments: json(draft), operation_id: 'fresh-small' });
    assert.equal(result.result.structuredContent.status, 201);
    expectedStates.set(definition.mailbox_id, await request(service, 'read_state', { mailbox_id: definition.mailbox_id }));
  }
  await service.close();
  const after = await contents(selected.stateDirectory);
  const recovered = await createService(selected);
  t.after(() => recovered.close());
  for (const [index, definition] of selected.configuration.mailboxes.entries()) {
    assert.deepEqual(await request(recovered, 'read_state', { mailbox_id: definition.mailbox_id }), expectedStates.get(definition.mailbox_id));
    assert.equal(JSON.parse(after[filename(definition.mailbox_id)]).document.durable.version, `outlook-officetown-owner-0.${index + 1}`);
  }
  assert.deepEqual(await contents(selected.stateDirectory), after);
});

for (const [name, version] of [['absent', undefined], ['null', null], ['number', 3], ['object', {}], ['array', []]]) {
  test(`authenticated ${name} durable version fails closed without rewrite and releases lease`, bounded, async t => {
    const selected = await setup('invalid-version-' + name);
    const path = join(selected.stateDirectory, filename('npc-a-mailbox'));
    const original = await readFile(path, 'utf8');
    await signed(selected, 'npc-a-mailbox', document => {
      if (version === undefined) delete document.durable.version;
      else document.durable.version = version;
      const { sha256, ...payload } = document.durable;
      document.durable.sha256 = createHash('sha256').update(JSON.stringify(payload)).digest('hex');
    });
    const before = await contents(selected.stateDirectory);
    await assert.rejects(createService(selected), { code: 'CHECKPOINT_INVALID' });
    assert.deepEqual(await contents(selected.stateDirectory), before);
    await writeFile(path, original, { mode: 0o600 });
    const recovered = await createService(selected);
    t.after(() => recovered.close());
    assert.equal((await request(recovered, 'health', {})).fenced_mailboxes, 0);
  });
}

const validReceipt = { digest: '0'.repeat(64), result: {} };
for (const [name, operations] of [
  ['invalid-tuple', [['only-key']]],
  ['non-string-key', [[3, validReceipt]]],
  ['invalid-digest', [['key', { digest: 'bad', result: {} }]]],
  ['wrong-error-kind', [['key', { digest: '0'.repeat(64), error: { code: 'OWNER_FENCED', message: 'forged' } }]]],
  ['ambiguous-result-error', [['key', { ...validReceipt, error: { code: 'NATIVE_REJECTED', message: 'x' } }]]],
  ['duplicate-receipts', [['key', validReceipt], ['key', validReceipt]]],
]) {
  test(`authenticated ${name} refuses before earlier missing checkpoint publication`, bounded, async () => {
    const selected = await setup(name);
    await rename(join(selected.stateDirectory, filename('npc-a-mailbox')), join(selected.stateDirectory, 'retained-a.json'));
    await signed(selected, 'npc-b-mailbox', document => { document.operations = operations; });
    const before = await contents(selected.stateDirectory);
    await assert.rejects(createService(selected), { code: 'CHECKPOINT_INVALID' });
    assert.deepEqual(await contents(selected.stateDirectory), before);
  });
}
