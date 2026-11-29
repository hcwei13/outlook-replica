import { randomBytes, randomUUID } from 'node:crypto';
import { readdir } from 'node:fs/promises';
import { join } from 'node:path';
import { acquireLease } from './lease.mjs';
import { assertServiceAuthority } from '../officetown-service-v0.4/authority.mjs';
import { STORAGE_FORMAT, createSegmentedStorage, privateDirectory, publishInitialFiles, readPrivateJson } from './storage.mjs';
import { createOfficeTownOutlookOwner } from '../officetown-owner-v0.4/core.mjs';
import { listTools as nativeListTools } from '../officetown-owner-v0.4/contract.mjs';
import { MEETING_TOOL_NAMES } from '../unified-v0.4/contract.mjs';
import { LIMITS, VERSION, ServiceError, canonical, digest, fields, identifier,
  privateConfiguration, record, requireCondition, validateBinding, validateRequest } from './protocol.mjs';

const meetingTools = new Set(MEETING_TOOL_NAMES);
const executionMethods = new Set(['call_tool', 'close_session']);
const bindingMethods = new Set(['list_tools', 'call_tool', 'close_session']);
const mutationMethods = new Set(['call_tool', 'project_inbound', 'project_calendar', 'advance_submission', 'close_session']);
const parameterFields = {
  list_tools: [['mailbox_id', 'binding'], ['expected_owner_epoch']],
  call_tool: [['mailbox_id', 'binding', 'name', 'arguments', 'operation_id'], ['expected_owner_epoch']],
  read_state: [['mailbox_id'], []],
  capacity: [['mailbox_id'], ['expected_owner_epoch']],
  submissions: [['mailbox_id'], []],
  project_inbound: [['mailbox_id', 'effect', 'message'], []],
  project_calendar: [['mailbox_id', 'effect', 'projection'], []],
  advance_submission: [['mailbox_id', 'submission_id'], ['content']],
  close_session: [['mailbox_id', 'binding', 'operation_id'], ['expected_owner_epoch']],
};

export function validateConfiguration(configuration) {
  requireCondition(fields(configuration, ['version', 'world_id', 'mailboxes'])
    && configuration.version === VERSION && identifier(configuration.world_id)
    && Array.isArray(configuration.mailboxes) && configuration.mailboxes.length > 0
    && configuration.mailboxes.length <= 64, 'INVALID_CONFIGURATION');
  const seen = new Set();
  const addresses = new Set();
  const principals = new Set();
  for (const mailbox of configuration.mailboxes) {
    requireCondition(fields(mailbox, ['mailbox_id', 'npc_id', 'address', 'configuration'])
      && identifier(mailbox.mailbox_id) && identifier(mailbox.npc_id)
      && typeof mailbox.address === 'string'
      && /^[a-z0-9._+-]+@lab\.invalid$/.test(mailbox.address)
      && record(mailbox.configuration), 'INVALID_CONFIGURATION');
    const config = mailbox.configuration;
    const domain = config.settings?.seed?.binding;
    requireCondition(domain?.mailbox_id === mailbox.mailbox_id
      && domain.principal_id === mailbox.npc_id && config.binding?.principal_id === mailbox.npc_id
      && config.world_id === configuration.world_id && identifier(domain.tenant_id), 'CONFIGURATION_BINDING_MISMATCH');
    const seed = JSON.parse(config.mail.seed_json);
    requireCondition(seed.mailbox_from?.emailAddress?.address === mailbox.address, 'CONFIGURATION_ADDRESS_MISMATCH');
    requireCondition(!seen.has(mailbox.mailbox_id) && !addresses.has(mailbox.address)
      && !principals.has(mailbox.npc_id), 'DUPLICATE_MAILBOX');
    seen.add(mailbox.mailbox_id); addresses.add(mailbox.address); principals.add(mailbox.npc_id);
  }
}

function operationKey(method, params) {
  if (method === 'call_tool' || method === 'close_session') {
    return digest([params.binding, params.operation_id]);
  }
  if (method === 'project_inbound') return 'inbound:' + params.effect?.effect_id;
  if (method === 'project_calendar') return 'calendar:' + params.effect?.effect_id;
  if (method === 'advance_submission') return 'advance:' + params.submission_id;
  return null;
}

function capacityCounter(used, limit) { return { used, limit, remaining: limit - used }; }

// Private Host API. No request from a model may be forwarded here verbatim.
export async function createService({ configuration, stateDirectory }) {
  configuration = privateConfiguration(configuration);
  validateConfiguration(configuration);
  const directory = await privateDirectory(stateDirectory);
  const lease = await acquireLease(join(directory, 'owner.lock'));
  const epoch = randomUUID();
  const mailboxes = new Map();
  let closed = false;
  let storage;
  try {
    const authorityGate = await assertServiceAuthority(directory);
    const configurationHash = digest(configuration);
    const existing = await readPrivateJson(join(directory, 'configuration.json'));
    const keyDocument = await readPrivateJson(join(directory, 'checkpoint-key.json'));
    const fresh = existing === null && keyDocument === null;
    // An interrupted bootstrap/import is not a new mailbox. Never publish a
    // different key over a retained database or silently start again from seed.
    if (fresh) requireCondition((await readdir(directory)).every(name => name === 'owner.lock'), 'STARTUP_INCOMPLETE');
    const configurationDocument = { hash: configurationHash, configuration, storage_format: STORAGE_FORMAT };
    requireCondition(fresh || (fields(existing, ['hash','configuration','storage_format'], ['authority_required'])
      && existing.hash === configurationHash && digest(existing.configuration) === configurationHash
      && existing.storage_format === STORAGE_FORMAT), 'CONFIGURATION_CONFLICT');
    requireCondition(existing?.authority_required === undefined
      || (authorityGate !== null && existing.authority_required === digest(authorityGate.plan)), 'AUTHORITY_PENDING');
    const keyData = fresh ? { key: randomBytes(32).toString('hex') } : keyDocument;
    requireCondition(fields(keyData, ['key']) && typeof keyData.key === 'string'
      && /^[a-f0-9]{64}$/.test(keyData.key), 'CHECKPOINT_KEY_INVALID');
    if (fresh) await publishInitialFiles(directory, [
      { filename: 'configuration.json', data: configurationDocument },
      { filename: 'checkpoint-key.json', data: keyData },
    ], () => lease.assertHeld());
    storage = await createSegmentedStorage({ directory, key: Buffer.from(keyData.key, 'hex'),
      configurationHash, epoch, assertHeld: () => lease.assertHeld(), fresh });
    if (!fresh) requireCondition(canonical(storage.mailboxIds().sort())
      === canonical(configuration.mailboxes.map(item => item.mailbox_id).sort()), 'CHECKPOINT_MISSING');
    for (const definition of configuration.mailboxes) {
      const owner = createOfficeTownOutlookOwner(definition.configuration);
      const entry = { definition, owner, queue: Promise.resolve(), queued: 0,
        fenced: false, ownerVersion: 'outlook-officetown-owner-0.4' };
      mailboxes.set(definition.mailbox_id, entry);
      if (!fresh) await owner.host.restoreDurable(storage.restore(definition.mailbox_id));
    }
    if (fresh) {
      await storage.initialize([...mailboxes.values()].map(entry => ({ mailbox: entry.definition.mailbox_id,
        active: entry.owner.host.exportDurable(), history: entry.owner.host.exportHistory() })));
      for (const entry of mailboxes.values()) entry.owner.host.acceptHistory();
    }
    async function persist(entry, receipt = null) {
      try {
        lease.assertHeld();
        storage.persist(entry.definition.mailbox_id, entry.owner.host.exportDurable(),
          entry.owner.host.exportHistory(), receipt);
        entry.owner.host.acceptHistory();
        lease.assertHeld();
      } catch {
        entry.fenced = true;
        throw new ServiceError('PERSISTENCE_UNKNOWN', 'Owner fenced; recover the original operation after restart.');
      }
    }

    async function execute(entry, method, params) {
      requireCondition(!closed && !entry.fenced, 'OWNER_FENCED');
      lease.assertHeld();
      // Check inside the serialized dispatch, before admission or cached returns.
      // Epoch is transport authority, not part of an operation's business identity.
      requireCondition(params.expected_owner_epoch === undefined || params.expected_owner_epoch === epoch,
        'OWNER_EPOCH_MISMATCH');
      if (method === 'capacity') {
        const state = await storage.capacity(entry.definition.mailbox_id);
        return { owner_version: entry.ownerVersion,
          operation_receipts: { used: state.operation_receipts, limit: null, remaining: null },
          queued_requests: capacityCounter(entry.queued, LIMITS.queuedRequests),
          checkpoint_bytes: capacityCounter(state.active_checkpoint_bytes, LIMITS.checkpointBytes),
          native: entry.owner.host.capacity(), storage: state };
      }
      const opKey = operationKey(method, params);
      const { expected_owner_epoch, ...operationParams } = params;
      const requestDigest = digest([method, operationParams]);
      const saved = opKey && storage.getReceipt(entry.definition.mailbox_id, opKey);
      if (saved) {
        requireCondition(saved.digest === requestDigest, 'OPERATION_CONFLICT');
        if (saved.error) throw new ServiceError(saved.error.code, saved.error.message);
        return structuredClone(saved.result);
      }
      if (method === 'list_tools') {
        // Pure read-only schema query: return the immutable native tool catalog
        // without opening an execution session or burning one of the mailbox's
        // 64 lifetime upload connections / persisting a checkpoint per wake.
        return structuredClone({
          tools: nativeListTools().tools.filter(tool => !meetingTools.has(tool.name)),
        });
      }
      if (mutationMethods.has(method) || executionMethods.has(method)) await storage.admit();
      const owner = entry.owner;
      let result;
      let session;
      let beforeState = digest(owner.host.readState());
      try {
        if (executionMethods.has(method)) {
          session = owner.openSession(params.binding);
          // Session admission intentionally changes connection bookkeeping;
          // compare tool effects after that separate, durable admission.
          beforeState = digest(owner.host.readState());
        }
        if (method === 'list_tools') result = await session.listTools();
        else if (method === 'read_state') result = owner.host.readState();
        else if (method === 'submissions') result = owner.host.submissions();
        else if (method === 'call_tool') {
          const before = new Set(owner.host.submissions().map(item => item.submission_id));
          const native = await session.callTool(params.name, params.arguments);
          result = { result: native, submission_ids: owner.host.submissions()
            .filter(item => !before.has(item.submission_id)).map(item => item.submission_id) };
        } else if (method === 'project_inbound') result = await owner.host.projectInbound(params.effect, params.message);
        else if (method === 'project_calendar') result = await owner.host.projectCalendar(params.effect, params.projection);
        else if (method === 'advance_submission') result = await owner.host.advanceSubmission(params.submission_id, params.content);
        else if (method === 'close_session') { await session.close(); result = { closed: true }; }
      } catch (error) {
        // All native transports are local. Only a rejection with unchanged
        // complete domain state can settle as rejected. Partial/poisoned effects
        // remain unknown and require recovery from the durable checkpoint.
        let unchanged = false;
        try { unchanged = digest(owner.host.readState()) === beforeState; } catch { /* Poisoned owner. */ }
        if (!unchanged) {
          entry.fenced = true;
          throw new ServiceError('OWNER_EFFECT_UNKNOWN', 'Owner fenced; recover the original operation after restart.');
        }
        const rejected = { code: 'NATIVE_REJECTED',
          message: identifier(error?.code) ? error.code : 'Native owner rejected the request.' };
        const receipt = opKey ? { key: opKey, value: { digest: requestDigest, error: rejected } } : null;
        // Native errors are replay-journaled too. Persist that history before
        // reporting a settled refusal or admitting another operation.
        await persist(entry, receipt);
        throw new ServiceError(rejected.code, rejected.message);
      }
      // Copy before storing: a caller cannot mutate the in-memory operation ledger.
      try { result = JSON.parse(JSON.stringify(result)); }
      catch {
        entry.fenced = true;
        throw new ServiceError('OWNER_EFFECT_UNKNOWN', 'Owner fenced; recover the original operation after restart.');
      }
      const receipt = opKey ? { key: opKey, value: { digest: requestDigest, result } } : null;
      if (mutationMethods.has(method) || executionMethods.has(method)) await persist(entry, receipt);
      return structuredClone(result);
    }

    return Object.freeze({
      epoch,
      // Private Host audit only; never part of the NPC tool catalog.
      readHistory(mailbox, after, limit) { requireCondition(!closed, 'OWNER_FENCED'); return storage.readHistory(mailbox, after, limit); },
      async request(raw) {
        // The private in-process caller also cannot alter a queued request.
        const request = structuredClone(validateRequest(raw));
        if (request.method === 'health') {
          requireCondition(fields(request.params, []));
          lease.assertHeld();
          requireCondition(!closed, 'OWNER_FENCED');
          return { version: VERSION, world_id: configuration.world_id, owner_epoch: epoch, storage_format: STORAGE_FORMAT,
            mailboxes: mailboxes.size, fenced_mailboxes: [...mailboxes.values()].filter(item => item.fenced).length };
        }
        const shape = parameterFields[request.method];
        requireCondition(shape !== undefined, 'METHOD_NOT_FOUND');
        const params = request.params;
        requireCondition(fields(params, ...shape) && identifier(params.mailbox_id));
        const entry = mailboxes.get(params.mailbox_id);
        requireCondition(entry !== undefined, 'MAILBOX_NOT_FOUND');
        if (bindingMethods.has(request.method)) validateBinding(params.binding, entry.definition.npc_id);
        if (params.expected_owner_epoch !== undefined) requireCondition(identifier(params.expected_owner_epoch));
        if (request.method === 'call_tool') requireCondition(identifier(params.name)
          && record(params.arguments) && identifier(params.operation_id));
        if (request.method === 'close_session') requireCondition(identifier(params.operation_id));
        if (request.method === 'advance_submission') requireCondition(identifier(params.submission_id)
          && (params.content === undefined || record(params.content)));
        if (request.method === 'project_inbound') requireCondition(record(params.effect)
          && identifier(params.effect.effect_id) && record(params.message));
        if (request.method === 'project_calendar') requireCondition(fields(params.effect,
          ['effect_id', 'world_id', 'tenant_id', 'meeting_id', 'principal_id'])
          && Object.values(params.effect).every(identifier) && record(params.projection));
        requireCondition(entry.queued < LIMITS.queuedRequests, 'CAPACITY');
        entry.queued += 1;
        const pending = entry.queue.then(() => execute(entry, request.method, params));
        entry.queue = pending.catch(() => {}).finally(() => { entry.queued -= 1; });
        return pending;
      },
      async close() {
        if (closed) return;
        closed = true;
        await Promise.all([...mailboxes.values()].map(entry => entry.queue));
        // Closing the process is not closing persisted execution sessions; their
        // connection affinity is needed by in-flight uploads after recovery.
        try { storage.close(); } finally { await lease.release(); }
      },
    });
  } catch (error) {
    for (const entry of mailboxes.values()) {
      try { entry.owner.close(); } catch { /* No candidate is exposed; disk is never rewritten here. */ }
    }
    try { storage?.close(); } finally { await lease.release(); }
    throw error;
  }
}

