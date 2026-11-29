import { createHmac, randomBytes, randomUUID, timingSafeEqual } from 'node:crypto';
import { join } from 'node:path';
import { acquireLease } from './lease.mjs';
import { bindConfiguration, privateDirectory, readPrivateJson, writePrivateJson } from './storage.mjs';
import { LIMITS, VERSION, ServiceError, canonical, digest, fields, identifier,
  record, requireCondition, validateBinding, validateRequest } from './protocol.mjs';

const executionMethods = new Set(['list_tools', 'call_tool', 'close_session']);
const mutationMethods = new Set(['call_tool', 'project_inbound', 'advance_submission', 'close_session']);
const parameterFields = {
  list_tools: [['mailbox_id', 'binding'], ['expected_owner_epoch']],
  call_tool: [['mailbox_id', 'binding', 'name', 'arguments', 'operation_id'], ['expected_owner_epoch']],
  read_state: [['mailbox_id'], []],
  submissions: [['mailbox_id'], []],
  project_inbound: [['mailbox_id', 'effect', 'message'], []],
  advance_submission: [['mailbox_id', 'submission_id'], ['content']],
  close_session: [['mailbox_id', 'binding', 'operation_id'], ['expected_owner_epoch']],
};

function validateConfiguration(configuration) {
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

function signature(key, data) {
  return createHmac('sha256', key).update(canonical(data)).digest('hex');
}

function verifySignature(key, data, mac) {
  requireCondition(typeof mac === 'string' && /^[a-f0-9]{64}$/.test(mac)
    && timingSafeEqual(Buffer.from(signature(key, data), 'hex'), Buffer.from(mac, 'hex')), 'CHECKPOINT_INTEGRITY');
}

function operationKey(method, params) {
  if (method === 'call_tool' || method === 'close_session') {
    return digest([params.binding, params.operation_id]);
  }
  if (method === 'project_inbound') return 'inbound:' + params.effect?.effect_id;
  if (method === 'advance_submission') return 'advance:' + params.submission_id;
  return null;
}

// Select only from this closed set, and only after checkpoint authentication and
// configuration/mailbox binding checks. Old journals retain their old admission
// and state-hash semantics; changing a request bound is not a data migration.
async function createOwner(configuration, version) {
  if (version === 'outlook-officetown-owner-0.1') {
    const { createOfficeTownOutlookOwner } = await import('../officetown-owner-v0.1/core.mjs');
    return createOfficeTownOutlookOwner(configuration);
  }
  requireCondition(version === 'outlook-officetown-owner-0.2', 'CHECKPOINT_OWNER_VERSION_UNSUPPORTED');
  const { createOfficeTownOutlookOwner } = await import('../officetown-owner-v0.2/core.mjs');
  return createOfficeTownOutlookOwner(configuration);
}

// Private Host API. No request from a model may be forwarded here verbatim.
export async function createService({ configuration, stateDirectory }) {
  validateConfiguration(configuration);
  const directory = await privateDirectory(stateDirectory);
  const lease = await acquireLease(join(directory, 'owner.lock'));
  const epoch = randomUUID();
  const mailboxes = new Map();
  let closed = false;
  try {
    const configurationHash = await bindConfiguration(directory, configuration);
    let keyDocument = await readPrivateJson(join(directory, 'checkpoint-key.json'));
    if (keyDocument === null) {
      keyDocument = { key: randomBytes(32).toString('hex') };
      await writePrivateJson(directory, 'checkpoint-key.json', keyDocument);
    }
    requireCondition(fields(keyDocument, ['key']) && /^[a-f0-9]{64}$/.test(keyDocument.key), 'CHECKPOINT_KEY_INVALID');
    const key = Buffer.from(keyDocument.key, 'hex');
    for (const definition of configuration.mailboxes) {
      const filename = 'mailbox-' + digest(definition.mailbox_id) + '.json';
      const saved = await readPrivateJson(join(directory, filename));
      let document = null;
      if (saved !== null) {
        requireCondition(fields(saved, ['document', 'mac']), 'CHECKPOINT_INVALID');
        verifySignature(key, saved.document, saved.mac);
        const doc = saved.document;
        requireCondition(fields(doc, ['version', 'configuration_hash', 'mailbox_id', 'durable', 'operations'])
          && doc.version === VERSION && doc.configuration_hash === configurationHash
          && doc.mailbox_id === definition.mailbox_id && Array.isArray(doc.operations)
          && doc.operations.length <= LIMITS.operationsPerMailbox, 'CHECKPOINT_BINDING_MISMATCH');
        requireCondition(record(doc.durable) && typeof doc.durable.version === 'string', 'CHECKPOINT_INVALID');
        document = doc;
      }
      const owner = await createOwner(definition.configuration,
        document === null ? 'outlook-officetown-owner-0.2' : document.durable.version);
      const entry = { definition, owner, filename, queue: Promise.resolve(), queued: 0,
        operations: new Map(), fenced: false };
      if (document !== null) {
        await owner.host.restoreDurable(document.durable);
        entry.operations = new Map(document.operations);
        requireCondition(entry.operations.size === document.operations.length, 'CHECKPOINT_INVALID');
      }
      mailboxes.set(definition.mailbox_id, entry);
      if (saved === null) await persist(entry);
    }

    async function persist(entry) {
      try {
        lease.assertHeld();
        const document = { version: VERSION, configuration_hash: configurationHash,
          mailbox_id: entry.definition.mailbox_id, durable: entry.owner.host.exportDurable(),
          operations: [...entry.operations] };
        await writePrivateJson(directory, entry.filename, { document, mac: signature(key, document) });
        lease.assertHeld();
      } catch (error) {
        // Once memory diverges from disk, never dispatch or return cached success.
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
      const opKey = operationKey(method, params);
      const { expected_owner_epoch, ...operationParams } = params;
      const requestDigest = digest([method, operationParams]);
      const saved = opKey && entry.operations.get(opKey);
      if (saved) {
        requireCondition(saved.digest === requestDigest, 'OPERATION_CONFLICT');
        if (saved.error) throw new ServiceError(saved.error.code, saved.error.message);
        return structuredClone(saved.result);
      }
      if (opKey) requireCondition(entry.operations.size < LIMITS.operationsPerMailbox, 'OPERATION_CAPACITY');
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
        if (opKey) entry.operations.set(opKey, { digest: requestDigest, error: rejected });
        // Native errors are replay-journaled too. Persist that history before
        // reporting a settled refusal or admitting another operation.
        await persist(entry);
        throw new ServiceError(rejected.code, rejected.message);
      }
      // Copy before storing: a caller cannot mutate the in-memory operation ledger.
      try { result = JSON.parse(JSON.stringify(result)); }
      catch {
        entry.fenced = true;
        throw new ServiceError('OWNER_EFFECT_UNKNOWN', 'Owner fenced; recover the original operation after restart.');
      }
      if (opKey) entry.operations.set(opKey, { digest: requestDigest, result });
      if (mutationMethods.has(method) || executionMethods.has(method)) await persist(entry);
      return structuredClone(result);
    }

    return Object.freeze({
      epoch,
      async request(raw) {
        // The private in-process caller also cannot alter a queued request.
        const request = structuredClone(validateRequest(raw));
        if (request.method === 'health') {
          requireCondition(fields(request.params, []));
          lease.assertHeld();
          requireCondition(!closed, 'OWNER_FENCED');
          return { version: VERSION, world_id: configuration.world_id, owner_epoch: epoch,
            mailboxes: mailboxes.size, fenced_mailboxes: [...mailboxes.values()].filter(item => item.fenced).length };
        }
        const shape = parameterFields[request.method];
        requireCondition(shape !== undefined, 'METHOD_NOT_FOUND');
        const params = request.params;
        requireCondition(fields(params, ...shape) && identifier(params.mailbox_id));
        const entry = mailboxes.get(params.mailbox_id);
        requireCondition(entry !== undefined, 'MAILBOX_NOT_FOUND');
        if (executionMethods.has(request.method)) validateBinding(params.binding, entry.definition.npc_id);
        if (params.expected_owner_epoch !== undefined) requireCondition(identifier(params.expected_owner_epoch));
        if (request.method === 'call_tool') requireCondition(identifier(params.name)
          && record(params.arguments) && identifier(params.operation_id));
        if (request.method === 'close_session') requireCondition(identifier(params.operation_id));
        if (request.method === 'advance_submission') requireCondition(identifier(params.submission_id)
          && (params.content === undefined || record(params.content)));
        if (request.method === 'project_inbound') requireCondition(record(params.effect)
          && identifier(params.effect.effect_id) && record(params.message));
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
        await lease.release();
      },
    });
  } catch (error) {
    await lease.release();
    throw error;
  }
}
