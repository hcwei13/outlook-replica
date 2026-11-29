import { createHmac, randomBytes, randomUUID, timingSafeEqual } from 'node:crypto';
import { lstat, mkdir, realpath, readdir } from 'node:fs/promises';
import { dirname, join, relative, resolve, sep } from 'node:path';
import { createOfficeTownOutlookOwner } from '../officetown-owner-v0.4/core.mjs';
import { createCheckpointStorage, STORAGE_FORMAT as LEGACY_FORMAT } from '../officetown-service-v0.5/storage.mjs';
import { validateConfiguration } from './core.mjs';
import { acquireLease } from './lease.mjs';
import { LIMITS, VERSION, canonical, digest, fields, privateConfiguration, requireCondition } from './protocol.mjs';
import { STORAGE_FORMAT, createSegmentedStorage, publishInitialFiles, readPrivateJson, writePrivateJson } from './storage.mjs';
import { RETIRED, PENDING, assertServiceAuthority, authenticateAuthority, authorityKey,
  directoryManifest, readDeploymentAuthority, signAuthority, strictJson } from '../officetown-service-v0.4/authority.mjs';

const validHash = value => typeof value === 'string' && /^[a-f0-9]{64}$/.test(value);

async function existingPrivateDirectory(path) {
  const resolved = resolve(path);
  const info = await lstat(resolved);
  requireCondition(info.isDirectory() && !info.isSymbolicLink() && info.uid === process.getuid()
    && (info.mode & 0o077) === 0 && await realpath(resolved) === resolved, 'INSECURE_STATE_DIRECTORY');
  return resolved;
}

function verifyCheckpoint(key, saved, configurationHash, mailbox) {
  requireCondition(fields(saved, ['document', 'mac']) && validHash(saved.mac), 'CHECKPOINT_INVALID');
  const expected = createHmac('sha256', key).update(canonical(saved.document)).digest('hex');
  requireCondition(timingSafeEqual(Buffer.from(expected, 'hex'), Buffer.from(saved.mac, 'hex')), 'CHECKPOINT_INTEGRITY');
  const document = saved.document;
  requireCondition(fields(document, ['version', 'configuration_hash', 'mailbox_id', 'durable', 'operations'])
    && document.version === VERSION && document.configuration_hash === configurationHash
    && document.mailbox_id === mailbox && Array.isArray(document.operations)
    && document.operations.length <= LIMITS.operationsPerMailbox, 'CHECKPOINT_BINDING_MISMATCH');
  requireCondition(document.durable?.version === 'outlook-officetown-owner-0.3', 'CHECKPOINT_OWNER_VERSION_UNSUPPORTED');
  const keys = new Set();
  for (const pair of document.operations) {
    requireCondition(Array.isArray(pair) && pair.length === 2 && typeof pair[0] === 'string'
      && pair[0].length > 0 && pair[0].length <= 512 && !keys.has(pair[0]), 'CHECKPOINT_INVALID');
    keys.add(pair[0]);
    const receipt = pair[1];
    requireCondition((fields(receipt, ['digest', 'result']) || fields(receipt, ['digest', 'error']))
      && validHash(receipt.digest), 'CHECKPOINT_INVALID');
    if (Object.hasOwn(receipt, 'error')) requireCondition(fields(receipt.error, ['code', 'message'])
      && receipt.error.code === 'NATIVE_REJECTED' && typeof receipt.error.message === 'string', 'CHECKPOINT_INVALID');
  }
  return document;
}

// Host-only, offline candidate preparation. The source must already be stopped.
// This does not retire the legacy authority, switch a deployment, or expose a
// model tool. An operator must separately select the successor and keep the old
// authority stopped. Interrupted targets remain retained, never silently reseeded.
export async function importLegacyCandidate({ configuration, sourceDirectory, stateDirectory }) {
  return importCandidate({ configuration, sourceDirectory, stateDirectory });
}

async function importCandidate({ configuration, sourceDirectory, stateDirectory, heldSource,
  gatePlan, fault = async () => {} }) {
  configuration = privateConfiguration(configuration);
  validateConfiguration(configuration);
  const source = await existingPrivateDirectory(sourceDirectory);
  const target = resolve(stateDirectory);
  const relation = relative(source, target);
  requireCondition(relation !== '' && (relation === '..' || relation.startsWith('..' + sep)), 'MIGRATION_TARGET_CONFLICT');
  requireCondition(await realpath(dirname(target)) === dirname(target), 'SYMLINK_STATE_DIRECTORY');
  const lock = await lstat(join(source, 'owner.lock'));
  requireCondition(lock.isFile() && !lock.isSymbolicLink() && lock.nlink === 1, 'INSECURE_LEASE_FILE');
  const sourceLease = heldSource ?? await acquireLease(join(source, 'owner.lock'));
  let targetLease;
  let storage;
  const owners = [];
  try {
    if (!heldSource) await assertServiceAuthority(source);
    const configurationHash = digest(configuration);
    const configured = await readPrivateJson(join(source, 'configuration.json'));
    const compressed = fields(configured, ['hash', 'configuration', 'storage_format'])
      && configured.storage_format === LEGACY_FORMAT;
    requireCondition((fields(configured, ['hash', 'configuration']) || compressed)
      && configured.hash === configurationHash && digest(configured.configuration) === configurationHash,
    'CONFIGURATION_CONFLICT');
    const keyDocument = await readPrivateJson(join(source, 'checkpoint-key.json'));
    requireCondition(fields(keyDocument, ['key']) && validHash(keyDocument.key), 'CHECKPOINT_KEY_INVALID');
    const key = Buffer.from(keyDocument.key, 'hex');
    const legacy = createCheckpointStorage({ directory: source, key, assertHeld: () => sourceLease.assertHeld() });
    const entries = [];
    const manifests = [];
    for (const definition of configuration.mailboxes) {
      sourceLease.assertHeld();
      const filename = 'mailbox-' + digest(definition.mailbox_id) + '.json';
      const original = await readPrivateJson(join(source, filename));
      const active = await readPrivateJson(join(source, filename + '.v5.json'));
      requireCondition(original !== null && (compressed ? active !== null : active === null), 'CHECKPOINT_MISSING');
      const saved = await legacy.restore(filename, original, active);
      const document = verifyCheckpoint(key, saved, configurationHash, definition.mailbox_id);
      const owner = createOfficeTownOutlookOwner(definition.configuration);
      owners.push(owner);
      // Replaying the original authenticated journal checks every outcome,
      // native-state digest and entropy position before publishing any target.
      await owner.host.restoreLegacyDurable(document.durable);
      entries.push({ mailbox: definition.mailbox_id, active: owner.host.exportDurable(),
        history: { ...owner.host.exportHistory(), legacy_checkpoint_sha256: digest(saved) },
        receipts: document.operations.map(([receiptKey, value]) => ({ key: receiptKey, value })) });
      manifests.push({ mailbox_id: definition.mailbox_id, checkpoint_sha256: digest(saved),
        journal_events: document.durable.journal.length, operation_receipts: document.operations.length });
    }
    sourceLease.assertHeld();
    // Exclusive creation rejects reuse, stale candidates and in-place import.
    await mkdir(target, { mode: 0o700 });
    await existingPrivateDirectory(target);
    targetLease = await acquireLease(join(target, 'owner.lock'));
    const successorKey = randomBytes(32);
    const assertHeld = () => { sourceLease.assertHeld(); targetLease.assertHeld(); };
    if (gatePlan) await publishInitialFiles(target, [{ filename: PENDING,
      data: signAuthority(successorKey, { status: 'preparing', plan: gatePlan, candidate_directory: target }) }], assertHeld);
    await fault('after_target_create');
    storage = await createSegmentedStorage({ directory: target, key: successorKey,
      configurationHash, epoch: randomUUID(), assertHeld, fresh: true });
    await storage.initialize(entries);
    // All mailboxes/history/receipts are committed before configuration/key
    // publication. Missing initialization material never activates a seed.
    storage.close(); storage = undefined;
    await fault('after_storage_commit');
    const report = { format: 'officetown-outlook-legacy-candidate/1', storage_format: STORAGE_FORMAT,
      source_directory: source, candidate_directory: target, configuration_hash: configurationHash,
      source_storage_format: compressed ? LEGACY_FORMAT : 'officetown-outlook-json/1',
      source_retired: false, deployment_switched: false, mailboxes: manifests };
    await publishInitialFiles(target, [
      { filename: 'configuration.json', data: { hash: configurationHash, configuration, storage_format: STORAGE_FORMAT,
        ...(gatePlan ? { authority_required: digest(gatePlan) } : {}) } },
      { filename: 'checkpoint-key.json', data: { key: successorKey.toString('hex') } },
      { filename: 'legacy-import.json', data: report },
    ], assertHeld);
    return report;
  } finally {
    try { storage?.close(); }
    finally {
      try { await targetLease?.release(); }
      finally {
        for (const owner of owners) { try { owner.close(); } catch { /* No candidate memory remains authoritative. */ } }
        if (!heldSource) await sourceLease.release();
      }
    }
  }
}

// Controlled, forward-only authority cutover. The Host has drained all calls and
// stopped the old owner, but keeps its deployment lease for the whole outage.
// Any interrupted candidate remains preserved; at most 16 fresh attempts exist.
export async function prepareLegacyCutover({ configuration, sourceDirectory, targetDirectory,
  migrationId, authorityPath, fault = async () => {} }) {
  configuration = privateConfiguration(configuration);
  validateConfiguration(configuration);
  const source = await existingPrivateDirectory(sourceDirectory);
  const target = resolve(targetDirectory);
  const relation = relative(source, target);
  requireCondition(relation !== '' && (relation === '..' || relation.startsWith('..' + sep))
    && !source.startsWith(target + sep) && await realpath(dirname(target)) === dirname(target), 'MIGRATION_TARGET_CONFLICT');
  const authority = await readDeploymentAuthority(authorityPath);
  const plan = { migration_id: migrationId, source_directory: source, target_directory: target,
    configuration_hash: digest(configuration), authority_path: authorityPath };
  requireCondition(authority.operation_id === migrationId && authority.source_directory === source
    && authority.target_directory === target && authority.configuration_hash === plan.configuration_hash
    && ['drained', 'imported', 'authority_switched', 'complete'].includes(authority.phase), 'MIGRATION_AUTHORITY_CONFLICT');
  const lease = await acquireLease(join(source, 'owner.lock'));
  try {
    const key = await authorityKey(source);
    let envelope = await strictJson(join(source, RETIRED));
    let fence = envelope === null ? null : authenticateAuthority(key, envelope);
    const sourceManifest = await directoryManifest(source);
    if (fence !== null) requireCondition(digest(fence.plan) === digest(plan)
      && digest(fence.source_manifest) === digest(sourceManifest), 'MIGRATION_SOURCE_CONFLICT');
    if (fence?.phase === 'retired') {
      const report = fence.report;
      requireCondition(report.migration_id === migrationId && report.configuration_hash === plan.configuration_hash
        && dirname(report.candidate_directory) === target, 'MIGRATION_REPORT_CONFLICT');
      const gate = authenticateAuthority(await authorityKey(report.candidate_directory),
        await strictJson(join(report.candidate_directory, PENDING)));
      requireCondition(digest(gate) === report.candidate_gate_sha256, 'MIGRATION_REPORT_CONFLICT');
      if (['drained', 'imported'].includes(authority.phase)) {
        const targetLease = await acquireLease(join(report.candidate_directory, 'owner.lock'));
        try { requireCondition(digest(await directoryManifest(report.candidate_directory)) === digest(gate.initial_manifest),
          'MIGRATION_CANDIDATE_CHANGED'); }
        finally { await targetLease.release(); }
      } else requireCondition(digest(authority.evidence?.report) === digest(report), 'MIGRATION_REPORT_CONFLICT');
      return structuredClone(report);
    }
    requireCondition(authority.phase === 'drained', 'MIGRATION_AUTHORITY_CONFLICT');
    if (fence === null) {
      // Publication is irreversible through normal APIs. Even a torn later
      // candidate cannot make this source eligible for startup again.
      fence = { format: 'officetown-outlook-retired/1', phase: 'frozen', plan, source_manifest: sourceManifest };
      await publishInitialFiles(source, [{ filename: RETIRED, data: signAuthority(key, fence) }], () => lease.assertHeld());
    } else requireCondition(fence.phase === 'frozen', 'MIGRATION_PHASE_CONFLICT');
    await fault('after_source_fence');
    await mkdir(target, { mode: 0o700 }).catch(error => { if (error.code !== 'EEXIST') throw error; });
    await existingPrivateDirectory(target);
    const entries = (await readdir(target)).sort();
    requireCondition(entries.every(name => /^attempt-\d{4}$/.test(name)) && entries.length < 17,
      'MIGRATION_ATTEMPT_CONFLICT');
    let candidate;
    let imported;
    let gate;
    for (const name of entries) {
      const path = await existingPrivateDirectory(join(target, name));
      const pending = await strictJson(join(path, PENDING));
      if (pending?.body?.status !== 'ready') continue; // Retain every partial attempt.
      const saved = authenticateAuthority(await authorityKey(path), pending);
      requireCondition(digest(saved.plan) === digest(plan) && saved.candidate_directory === path,
        'MIGRATION_ATTEMPT_CONFLICT');
      requireCondition(candidate === undefined, 'MIGRATION_MULTIPLE_CANDIDATES');
      const candidateLease = await acquireLease(join(path, 'owner.lock'));
      try { requireCondition(digest(await directoryManifest(path)) === digest(saved.initial_manifest), 'MIGRATION_CANDIDATE_CHANGED'); }
      finally { await candidateLease.release(); }
      candidate = path; gate = saved;
      imported = await strictJson(join(path, 'legacy-import.json'));
    }
    if (!candidate) {
      requireCondition(entries.length < 16, 'MIGRATION_ATTEMPT_CAPACITY');
      const index = entries.length === 0 ? 0 : Math.max(...entries.map(name => Number(name.slice(8)))) + 1;
      requireCondition(index < 16, 'MIGRATION_ATTEMPT_CAPACITY');
      candidate = join(target, 'attempt-' + String(index).padStart(4, '0'));
      imported = await importCandidate({ configuration, sourceDirectory: source, stateDirectory: candidate,
        heldSource: lease, gatePlan: plan, fault });
      const candidateLease = await acquireLease(join(candidate, 'owner.lock'));
      try {
        gate = { format: 'officetown-outlook-candidate-authority/1', status: 'ready', plan,
          candidate_directory: candidate, initial_manifest: await directoryManifest(candidate) };
        await writePrivateJson(candidate, PENDING, signAuthority(await authorityKey(candidate), gate));
      } finally { await candidateLease.release(); }
      await fault('after_candidate_publish');
    }
    requireCondition(digest(await directoryManifest(source)) === digest(sourceManifest), 'MIGRATION_SOURCE_CHANGED');
    const report = { format: 'officetown-outlook-authority-cutover/1', migration_id: migrationId,
      source_directory: source, target_directory: target, candidate_directory: candidate,
      configuration_hash: plan.configuration_hash, source_retired: true, deployment_switched: false,
      source_manifest: sourceManifest, candidate_gate_sha256: digest(gate), imported };
    lease.assertHeld();
    await writePrivateJson(source, RETIRED, signAuthority(key, { ...fence, phase: 'retired', report }));
    await fault('after_source_retired');
    return report;
  } finally { await lease.release(); }
}
