import { createHmac, randomBytes, randomUUID, timingSafeEqual } from 'node:crypto';
import { join } from 'node:path';
import { acquireLease } from './lease.mjs';
import { assertServiceAuthority } from '../officetown-service-v0.4/authority.mjs';
import { STORAGE_FORMAT, bindConfiguration, createCheckpointStorage, legacyConfigurationArchive,
  privateDirectory, publishInitialFiles, readPrivateJson, writePrivateJson } from './storage.mjs';
import { LIMITS, VERSION, ServiceError, canonical, digest, fields, identifier,
  privateConfiguration, record, requireCondition, validateBinding, validateRequest } from './protocol.mjs';

const executionMethods = new Set(['list_tools', 'call_tool', 'close_session']);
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
  if (method === 'project_calendar') return 'calendar:' + params.effect?.effect_id;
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
  if (version === 'outlook-officetown-owner-0.2') {
    const { createOfficeTownOutlookOwner } = await import('../officetown-owner-v0.2/core.mjs');
    return createOfficeTownOutlookOwner(configuration);
  }
  requireCondition(version === 'outlook-officetown-owner-0.3', 'CHECKPOINT_OWNER_VERSION_UNSUPPORTED');
  const { createOfficeTownOutlookOwner } = await import('../officetown-owner-v0.3/core.mjs');
  return createOfficeTownOutlookOwner(configuration);
}

function restoreOperations(operations) {
  for (const pair of operations) {
    requireCondition(Array.isArray(pair) && pair.length === 2
      && typeof pair[0] === 'string' && pair[0].length > 0 && pair[0].length <= 512,
    'CHECKPOINT_INVALID');
    const receipt = pair[1];
    requireCondition((fields(receipt, ['digest', 'result']) || fields(receipt, ['digest', 'error']))
      && typeof receipt.digest === 'string' && /^[a-f0-9]{64}$/.test(receipt.digest), 'CHECKPOINT_INVALID');
    if (Object.hasOwn(receipt, 'error')) requireCondition(fields(receipt.error, ['code', 'message'])
      && receipt.error.code === 'NATIVE_REJECTED' && typeof receipt.error.message === 'string', 'CHECKPOINT_INVALID');
  }
  const result = new Map(operations);
  requireCondition(result.size === operations.length, 'CHECKPOINT_INVALID');
  return result;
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
  try {
    await assertServiceAuthority(directory);
    const { hash: configurationHash, missing: missingConfiguration, legacy: legacyConfiguration } = await bindConfiguration(directory, configuration);
    let keyDocument = await readPrivateJson(join(directory, 'checkpoint-key.json'));
    const missingKey = keyDocument === null;
    const candidates = [];
    for (const definition of configuration.mailboxes) {
      const filename = 'mailbox-' + digest(definition.mailbox_id) + '.json';
      const saved = await readPrivateJson(join(directory, filename));
      const active = await readPrivateJson(join(directory, filename + '.v5.json'));
      requireCondition(missingConfiguration || (saved !== null && (legacyConfiguration || active !== null)), 'CHECKPOINT_MISSING');
      candidates.push({ definition, filename, saved, active });
    }
    if (missingKey) {
      requireCondition(candidates.every(item => item.saved === null && item.active === null), 'CHECKPOINT_KEY_MISSING');
      keyDocument = { key: randomBytes(32).toString('hex') };
    }
    requireCondition(fields(keyDocument, ['key']) && typeof keyDocument.key === 'string'
      && /^[a-f0-9]{64}$/.test(keyDocument.key), 'CHECKPOINT_KEY_INVALID');
    const key = Buffer.from(keyDocument.key, 'hex');
    const storage = createCheckpointStorage({ directory, key, assertHeld: () => lease.assertHeld() });
    const initialFiles = [];
    const preparedEntries = [];
    const configurationDocument = { hash: configurationHash, configuration, storage_format: STORAGE_FORMAT };
    if (missingConfiguration) initialFiles.push({ filename: 'configuration.json', data: configurationDocument });
    if (missingKey) initialFiles.push({ filename: 'checkpoint-key.json', data: keyDocument });
    async function addInitialFile(item) {
      const existing = await readPrivateJson(join(directory, item.filename));
      if (existing === null) initialFiles.push(item);
      else requireCondition(canonical(existing) === canonical(item.data), 'STORAGE_INTEGRITY');
    }
    for (const { definition, filename, saved: legacy, active } of candidates) {
      const saved = await storage.restore(filename, legacy, active);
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
      const ownerVersion = document === null ? 'outlook-officetown-owner-0.3' : document.durable.version;
      const owner = await createOwner(definition.configuration, ownerVersion);
      const entry = { definition, owner, filename, queue: Promise.resolve(), queued: 0,
        operations: new Map(), fenced: false, ownerVersion, checkpointBytes: 0 };
      mailboxes.set(definition.mailbox_id, entry);
      if (document !== null) {
        await owner.host.restoreDurable(document.durable);
        entry.operations = restoreOperations(document.operations);
      }
      if (active === null) {
        const data = saved ?? checkpoint(entry);
        if (legacy === null) initialFiles.push({ filename, data });
        const prepared = await storage.prepare(filename, data);
        for (const item of prepared.files) await addInitialFile(item);
        preparedEntries.push({ entry, prepared });
      }
    }
    if (legacyConfiguration) {
      await addInitialFile({ filename: 'configuration-v4-original.json',
        data: await legacyConfigurationArchive(directory) });
    }
    // Every existing checkpoint and every candidate owner has passed admission.
    // This helper pre-serializes all documents and never replaces an existing path.
    await publishInitialFiles(directory, initialFiles, () => lease.assertHeld());
    // Publish the downgrade fence only after every signed generation is durable,
    // and before exposing any operation against the new active heads.
    if (legacyConfiguration) {
      lease.assertHeld();
      await writePrivateJson(directory, 'configuration.json', configurationDocument);
      lease.assertHeld();
    }
    for (const { entry, prepared } of preparedEntries) storage.accept(entry.filename, prepared);
    for (const entry of mailboxes.values()) entry.checkpointBytes = storage.capacity(entry.filename).active_checkpoint_bytes;

    function checkpoint(entry) {
      const document = { version: VERSION, configuration_hash: configurationHash,
        mailbox_id: entry.definition.mailbox_id, durable: entry.owner.host.exportDurable(),
        operations: [...entry.operations] };
      return { document, mac: signature(key, document) };
    }

    async function persist(entry) {
      try {
        lease.assertHeld();
        entry.checkpointBytes = await storage.persist(entry.filename, checkpoint(entry));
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
      if (method === 'capacity') {
        return { owner_version: entry.ownerVersion,
          operation_receipts: capacityCounter(entry.operations.size, LIMITS.operationsPerMailbox),
          queued_requests: capacityCounter(entry.queued, LIMITS.queuedRequests),
          checkpoint_bytes: capacityCounter(entry.checkpointBytes, LIMITS.checkpointBytes),
          native: typeof entry.owner.host.capacity === 'function' ? entry.owner.host.capacity() : null,
          storage: storage.capacity(entry.filename) };
      }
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
        await lease.release();
      },
    });
  } catch (error) {
    for (const entry of mailboxes.values()) {
      try { entry.owner.close(); } catch { /* No candidate is exposed; disk is never rewritten here. */ }
    }
    await lease.release();
    throw error;
  }
}
