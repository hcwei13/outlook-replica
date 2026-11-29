import assert from 'node:assert/strict';
import { test } from 'node:test';
import { mkdtemp, mkdir, readFile, readdir, writeFile, chmod, symlink } from 'node:fs/promises';
import { join, resolve } from 'node:path';
import { createConnection } from 'node:net';
import { spawn } from 'node:child_process';
import { once } from 'node:events';
import { fileURLToPath } from 'node:url';
import { createService } from './core.mjs';
import { startServer } from './server.mjs';
import { createLabConfiguration } from './fixture.mjs';
import { acquireLease } from './lease.mjs';

const evidence = process.env.OUTLOOK_SERVICE_EVIDENCE_DIRECTORY;
assert.ok(evidence, 'Set a fresh lab-owned OUTLOOK_SERVICE_EVIDENCE_DIRECTORY.');
await mkdir(evidence, { recursive: true, mode: 0o700 });
const run = await mkdtemp(join(resolve(evidence), 'service-tests-'));
const paths = [];
const binding = { principal_id: 'npc-a', task_id: 'task-1', attempt_id: 'attempt-1' };
const mailbox_id = 'npc-a-mailbox';
let sequence = 0;
function request(service, method, params) {
  return service.request({ id: String(++sequence), method, params });
}
function call(service, name, args, operation_id, selected = binding) {
  return request(service, 'call_tool', { mailbox_id, binding: selected, name, arguments: args, operation_id });
}
const json = value => ({ body: { content_type: 'application/json', text: JSON.stringify(value) } });
const draft = { subject: 'Local test', body: { contentType: 'text', content: 'Synthetic bytes only.' },
  toRecipients: [{ emailAddress: { address: 'npc-b@lab.invalid' } }],
  ccRecipients: [], replyTo: [], isRead: false };
function content(result) { return JSON.parse(result.result.structuredContent.body.data); }
async function setup(name) {
  const stateDirectory = join(run, name);
  const configuration = createLabConfiguration();
  return { stateDirectory, configuration, service: await createService({ stateDirectory, configuration }) };
}
async function rpc(path, payload) {
  return new Promise((resolveReply, reject) => {
    const socket = createConnection(path);
    let response = '';
    socket.setTimeout(3000, () => socket.destroy(new Error('RPC timeout')));
    socket.on('error', reject);
    socket.once('connect', () => socket.write(JSON.stringify(payload) + '\n'));
    socket.on('data', chunk => { response += chunk; });
    socket.on('end', () => { try { resolveReply(JSON.parse(response)); } catch (error) { reject(error); } });
  });
}

test('one mailbox survives task changes; exact operation replay and conflicts', { timeout: 30000 }, async () => {
  const { service } = await setup('tasks');
  try {
    const tools = await request(service, 'list_tools', { mailbox_id, binding });
    assert.equal(tools.tools.length, 42);
    assert.equal(tools.tools.some(tool => /meeting/.test(tool.name)), false);
    const first = await call(service, 'outlook_mail_create_draft', json(draft), 'draft-1');
    assert.equal(first.result.structuredContent.status, 201);
    assert.deepEqual(await call(service, 'outlook_mail_create_draft', json(draft), 'draft-1'), first);
    await assert.rejects(call(service, 'outlook_mail_create_draft', json({ ...draft, subject: 'Changed' }), 'draft-1'), { code: 'OPERATION_CONFLICT' });
    const next = await call(service, 'outlook_mail_list', {}, 'list-1', { ...binding, task_id: 'task-2', attempt_id: 'attempt-2' });
    assert.equal(content(next).value.length, 1);
    await assert.rejects(call(service, 'outlook_mail_list', {}, 'bad-identity', { ...binding, principal_id: 'npc-b' }), { code: 'PRINCIPAL_MISMATCH' });
  } finally { await service.close(); }
});

test('durable restart preserves mailbox bytes, operation receipt and new owner epoch', { timeout: 30000 }, async t => {
  const selected = await setup('restart');
  t.after(() => selected.service.close());
  const original = await call(selected.service, 'outlook_mail_create_draft', json(draft), 'original');
  const before = await request(selected.service, 'read_state', { mailbox_id });
  const epoch = selected.service.epoch;
  await selected.service.close();
  const recovered = await createService(selected);
  try {
    assert.notEqual(recovered.epoch, epoch);
    assert.deepEqual(await request(recovered, 'read_state', { mailbox_id }), before);
    assert.deepEqual(await call(recovered, 'outlook_mail_create_draft', json(draft), 'original'), original);
    assert.equal(content(await call(recovered, 'outlook_mail_list', {}, 'after-restart')).value.length, 1);
  } finally { await recovered.close(); }
});

test('same mailbox concurrent operations serialize and duplicate mutations occur once', { timeout: 30000 }, async () => {
  const { service } = await setup('concurrent');
  try {
    const results = await Promise.all(Array.from({ length: 8 }, () => call(service, 'outlook_mail_create_draft', json(draft), 'shared')));
    for (const result of results) assert.deepEqual(result, results[0]);
    assert.equal(content(await call(service, 'outlook_mail_list', {}, 'list')).value.length, 1);
  } finally { await service.close(); }
});

test('accepted send and native advance remain separate from recipient delivery', { timeout: 30000 }, async () => {
  const { service } = await setup('send');
  try {
    const result = await call(service, 'outlook_mail_send', json({ message: draft }), 'send');
    assert.equal(result.result.structuredContent.status, 202);
    assert.equal(result.submission_ids.length, 1);
    const [submission] = await request(service, 'submissions', { mailbox_id });
    assert.equal(submission.payload.body.content, draft.body.content);
    const advance = { mailbox_id, submission_id: result.submission_ids[0] };
    await request(service, 'advance_submission', advance);
    await request(service, 'advance_submission', advance);
    const recipient = await request(service, 'read_state', { mailbox_id: 'npc-b-mailbox' });
    assert.equal(recipient.mail.state.messages.length, 0);
  } finally { await service.close(); }
});

test('inbound effect is durable; replay after deletion cannot resurrect mail', { timeout: 30000 }, async t => {
  const selected = await setup('inbound');
  t.after(() => selected.service.close());
  const effect = { effect_id: 'effect-1', world_id: selected.configuration.world_id,
    tenant_id: 'scaling-lab-outlook-tenant', principal_id: 'npc-a', mailbox_id, thread_id: 'thread-1' };
  const message = { subject: draft.subject, body: draft.body,
    from: { emailAddress: { address: 'npc-b@lab.invalid' } },
    toRecipients: [{ emailAddress: { address: 'npc-a@lab.invalid' } }], ccRecipients: [], replyTo: [],
    receivedDateTime: '2030-01-01T00:01:00.000Z', conversationId: 'thread-1', attachments: [] };
  const params = { mailbox_id, effect, message };
  const projection = await request(selected.service, 'project_inbound', params);
  assert.ok(projection.message_id);
  await call(selected.service, 'outlook_mail_delete', { message_id: projection.message_id }, 'delete');
  const after = await request(selected.service, 'read_state', { mailbox_id });
  await selected.service.close();
  const recovered = await createService(selected);
  try {
    await request(recovered, 'project_inbound', params);
    assert.deepEqual(await request(recovered, 'read_state', { mailbox_id }), after);
    await assert.rejects(request(recovered, 'project_inbound', { ...params, message: { ...message, subject: 'tamper' } }), { code: 'OPERATION_CONFLICT' });
  } finally { await recovered.close(); }
});

test('kernel lease refuses a second owner and releases after close', { timeout: 30000 }, async t => {
  const selected = await setup('lease');
  t.after(() => selected.service.close());
  await assert.rejects(createService(selected), { code: 'OWNER_ALREADY_RUNNING' });
  await selected.service.close();
  const next = await createService(selected);
  await next.close();
});

test('lease refuses symlinks and non-private files', { timeout: 30000 }, async () => {
  const directory = join(run, 'unsafe-lease');
  await mkdir(directory, { mode: 0o700 });
  const target = join(directory, 'target');
  await writeFile(target, '', { mode: 0o600 });
  await symlink(target, join(directory, 'link'));
  await assert.rejects(acquireLease(join(directory, 'link')));
  await chmod(target, 0o644);
  await assert.rejects(acquireLease(target), { code: 'INSECURE_LEASE_FILE' });
});

test('checkpoint tamper and configuration drift reject startup', { timeout: 30000 }, async t => {
  const selected = await setup('tamper');
  t.after(() => selected.service.close());
  await call(selected.service, 'outlook_mail_create_draft', json(draft), 'draft');
  await selected.service.close();
  const drift = structuredClone(selected.configuration);
  drift.world_id = 'another-world';
  for (const entry of drift.mailboxes) entry.configuration.world_id = drift.world_id;
  await assert.rejects(createService({ ...selected, configuration: drift }), { code: 'CONFIGURATION_CONFLICT' });
  const filename = (await readdir(selected.stateDirectory)).find(name => name.startsWith('mailbox-'));
  const file = join(selected.stateDirectory, filename);
  const checkpoint = JSON.parse(await readFile(file, 'utf8'));
  checkpoint.document.durable.state_sha256 = 'f'.repeat(64);
  await writeFile(file, JSON.stringify(checkpoint), { mode: 0o600 });
  await assert.rejects(createService(selected), { code: 'CHECKPOINT_INTEGRITY' });
});

test('private IPC round trip uses real owner and rejects spoofed principal', { timeout: 30000 }, async () => {
  const socketDirectory = await mkdtemp('/tmp/officetown-scaling-lab-outlook-');
  paths.push(socketDirectory);
  const server = await startServer({ configuration: createLabConfiguration(),
    stateDirectory: join(run, 'ipc'), socketPath: join(socketDirectory, 'owner.sock') });
  try {
    const health = await rpc(server.socketPath, { id: 'health', method: 'health', params: {} });
    assert.equal(health.result.world_id, 'scaling-lab-outlook');
    const response = await rpc(server.socketPath, { id: 'list', method: 'call_tool',
      params: { mailbox_id, binding, name: 'outlook_mail_list', arguments: {}, operation_id: 'ipc-list' } });
    assert.equal(response.result.result.structuredContent.status, 200);
    const denied = await rpc(server.socketPath, { id: 'wrong', method: 'list_tools',
      params: { mailbox_id, binding: { ...binding, principal_id: 'npc-b' } } });
    assert.equal(denied.error.code, 'PRINCIPAL_MISMATCH');
  } finally {
    await server.close();
    await writeFile(join(run, 'runtime-environment.json'), JSON.stringify({ node: process.execPath,
      run, temporary_paths: paths, real_accounts: false, models: false, external_mail: false }, null, 2), { mode: 0o600 });
  }
});

test('invalid native input is durably rejected without disabling the mailbox', { timeout: 30000 }, async t => {
  const selected = await setup('native-rejection');
  t.after(() => selected.service.close());
  const invalid = json({ subject: 'Incomplete body' });
  await assert.rejects(call(selected.service, 'outlook_mail_create_draft', invalid, 'invalid'), { code: 'NATIVE_REJECTED' });
  await call(selected.service, 'outlook_mail_create_draft', json(draft), 'valid');
  const before = await request(selected.service, 'read_state', { mailbox_id });
  await selected.service.close();
  const recovered = await createService(selected);
  t.after(() => recovered.close());
  await assert.rejects(call(recovered, 'outlook_mail_create_draft', invalid, 'invalid'), { code: 'NATIVE_REJECTED' });
  assert.deepEqual(await request(recovered, 'read_state', { mailbox_id }), before);
  assert.equal(content(await call(recovered, 'outlook_mail_list', {}, 'still-active')).value.length, 1);
});

test('epoch fence rejects stale task grants before dispatch; fresh epoch can recover original operation', { timeout: 30000 }, async t => {
  const selected = await setup('epoch-fence');
  t.after(() => selected.service.close());
  const epoch = selected.service.epoch;
  await assert.rejects(request(selected.service, 'list_tools', { mailbox_id, binding,
    expected_owner_epoch: 'stale-epoch' }), { code: 'OWNER_EPOCH_MISMATCH' });
  const params = { mailbox_id, binding, name: 'outlook_mail_create_draft', arguments: json(draft),
    operation_id: 'epoch-draft', expected_owner_epoch: epoch };
  const original = await request(selected.service, 'call_tool', params);
  await selected.service.close();
  const recovered = await createService(selected);
  t.after(() => recovered.close());
  const before = await request(recovered, 'read_state', { mailbox_id });
  await assert.rejects(request(recovered, 'call_tool', params), { code: 'OWNER_EPOCH_MISMATCH' });
  assert.deepEqual(await request(recovered, 'read_state', { mailbox_id }), before);
  assert.deepEqual(await request(recovered, 'call_tool', { ...params,
    expected_owner_epoch: recovered.epoch }), original);
  assert.equal(content(await call(recovered, 'outlook_mail_list', {}, 'epoch-count')).value.length, 1);
});

test('abrupt owned-process crash releases kernel leases and recovers acknowledged operation', { timeout: 30000 }, async t => {
  const socketDirectory = await mkdtemp('/tmp/officetown-scaling-lab-outlook-crash-');
  paths.push(socketDirectory);
  const configuration = createLabConfiguration();
  const configurationPath = join(run, 'crash-config.json');
  const stateDirectory = join(run, 'crash-state');
  const socketPath = join(socketDirectory, 'owner.sock');
  await writeFile(configurationPath, JSON.stringify(configuration), { mode: 0o600 });
  const child = spawn(process.execPath, [fileURLToPath(new URL('./main.mjs', import.meta.url)),
    configurationPath, stateDirectory, socketPath], { stdio: ['ignore', 'pipe', 'pipe'],
    env: { PATH: '/usr/bin:/bin' } });
  let diagnostics = '';
  child.stderr.on('data', chunk => { diagnostics += chunk; });
  t.after(async () => {
    if (child.exitCode === null && child.signalCode === null) {
      const stopped = once(child, 'exit');
      child.kill('SIGTERM');
      await stopped;
    }
    await writeFile(join(run, 'crash-runtime-environment.json'), JSON.stringify({
      node: process.execPath, run, temporary_paths: [socketDirectory], owned_pid: child.pid,
      crash_signal: 'SIGKILL', diagnostics, real_accounts: false, models: false,
    }, null, 2), { mode: 0o600 });
  });
  await new Promise((resolveReady, reject) => {
    const timer = setTimeout(() => reject(new Error('Owned service readiness timeout')), 5000);
    let output = '';
    function finish(error) { clearTimeout(timer); error ? reject(error) : resolveReady(); }
    child.once('error', finish);
    child.once('exit', () => finish(new Error('Owned service exited before readiness')));
    child.stdout.on('data', chunk => {
      output += chunk;
      if (output.includes('\n')) {
        try { assert.equal(JSON.parse(output.trim()).ready, true); finish(); }
        catch (error) { finish(error); }
      }
    });
  });
  const payload = { id: 'crash-draft', method: 'call_tool', params: {
    mailbox_id, binding, name: 'outlook_mail_create_draft', arguments: json(draft), operation_id: 'survive-crash' } };
  const original = await rpc(socketPath, payload);
  assert.equal(original.result.result.structuredContent.status, 201);
  const exited = once(child, 'exit');
  child.kill('SIGKILL'); // Only the child created above, never a discovered/shared PID.
  await exited;
  let recovered;
  for (let attempt = 0; attempt < 20; attempt++) {
    try { recovered = await startServer({ configuration, stateDirectory, socketPath }); break; }
    catch (error) {
      if (error.code !== 'OWNER_ALREADY_RUNNING' || attempt === 19) throw error;
      // The helper observes pipe EOF asynchronously after its parent exits.
      await new Promise(resolveDelay => setTimeout(resolveDelay, 25));
    }
  }
  t.after(() => recovered.close());
  assert.deepEqual(await rpc(socketPath, payload), original);
  const listed = await call(recovered.service, 'outlook_mail_list', {}, 'after-crash');
  assert.equal(content(listed).value.length, 1);
});
