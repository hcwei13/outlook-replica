import { createHash } from 'node:crypto';
import { EnvironmentIncompleteError } from '../adapter/core.mjs';
import { denseArray, fields, scalarString, signalAborted } from '../adapter-v0.2/data.mjs';
import { LIMITS, PROFILE, SETTINGS_FIELDS } from '../settings-v0.1/profile.mjs';
import { modeled, parsePatch, sameBinding, validateSeed, validateSettings } from '../settings-v0.1/validation.mjs';

const hostMessages = Object.freeze({
  INVALID_CONFIGURATION: 'Settings Host configuration does not match the pinned contract.',
  INVALID_ARGUMENTS: 'Settings Host arguments do not match the pinned contract.',
  BINDING_MISMATCH: 'Settings Host binding does not match this instance.',
  INVALID_SNAPSHOT: 'Settings snapshot is not an issued handle from this instance.',
  REVISION_CONFLICT: 'Settings current revision does not match the expected revision.',
  CAPACITY: 'Settings local retained-state capacity is exhausted.',
  CANCELLED: 'Settings Host cancelled before its local commit.',
});

export class OutlookSettingsHostError extends Error {
  constructor(code) {
    super(hostMessages[code]);
    this.name = 'OutlookSettingsHostError';
    this.code = code;
  }
}

function digest(settings) {
  return createHash('sha256').update(JSON.stringify(settings), 'utf8').digest('hex');
}

function response(settings) {
  return { status: 200, headers: [{ name: 'Content-Type', value: 'application/json' }],
    body: new TextEncoder().encode(JSON.stringify(settings)) };
}

export function createOutlookSettingsBackend(configuration) {
  let validated;
  try {
    modeled(fields(configuration, ['seed']));
    validated = validateSeed(configuration.seed);
  } catch { throw new OutlookSettingsHostError('INVALID_CONFIGURATION'); }
  const fixedBinding = Object.freeze(validated.binding);
  let current = { settings: validated.mailboxSettings, revision: 0, history: [] };
  const snapshots = new Map();

  function view(state = current) {
    return { profile_id: PROFILE.id, profile_version: PROFILE.version, binding: { ...fixedBinding },
      revision: state.revision, mailboxSettings: structuredClone(state.settings), state_sha256: digest(state.settings) };
  }

  function prepareCommit(settings, operation, suppliedFields) {
    modeled(current.history.length < LIMITS.history && current.revision < LIMITS.revision);
    const checked = validateSettings(settings);
    const afterRevision = current.revision + 1;
    const event = { sequence: afterRevision, operation, beforeRevision: current.revision, afterRevision,
      suppliedFields: [...suppliedFields],
      changedFields: SETTINGS_FIELDS.filter(key => JSON.stringify(current.settings[key]) !== JSON.stringify(checked[key])),
      beforeSha256: digest(current.settings), afterSha256: digest(checked) };
    return { settings: checked, revision: afterRevision, history: [...current.history, event] };
  }

  function transport(request, context) {
    try {
      modeled(fields(context, ['binding', 'grants'], ['signal']) && sameBinding(context.binding, fixedBinding));
      modeled(denseArray(context.grants) && context.grants.every(grant => scalarString(grant)));
      modeled(!signalAborted(context.signal));
      modeled(fields(request, ['operationId', 'method', 'target', 'headers', 'body'])
        && request.target === '/v1.0/me/mailboxSettings' && denseArray(request.headers, 1));
      const get = request.operationId === 'mailbox_settings.get' && request.method === 'GET';
      const update = request.operationId === 'mailbox_settings.update' && request.method === 'PATCH';
      modeled(get || update);
      modeled(context.grants.includes('MailboxSettings.ReadWrite') || (get && context.grants.includes('MailboxSettings.Read')));
      if (get) {
        modeled(request.headers.length === 0 && request.body === null);
        return response(current.settings);
      }
      modeled(request.headers.length === 1 && fields(request.headers[0], ['name', 'value'])
        && request.headers[0].name === 'Content-Type' && request.headers[0].value === 'application/json');
      const patch = parsePatch(request.body);
      const candidate = prepareCommit({ ...current.settings, ...patch }, 'mailbox_settings.update', Object.keys(patch));
      const result = response(patch); // Prepare all fallible output before state publication.
      modeled(!signalAborted(context.signal));
      current = candidate; // Single synchronous commit: settings + revision + accepted history.
      return result;
    } catch { throw new EnvironmentIncompleteError(); }
  }

  function hostArguments(args, required = [], optional = []) {
    if (!fields(args, ['binding', ...required], optional)) throw new OutlookSettingsHostError('INVALID_ARGUMENTS');
    try { modeled(sameBinding(args.binding, fixedBinding)); }
    catch { throw new OutlookSettingsHostError('BINDING_MISMATCH'); }
  }

  function recognized(handle) {
    if (!snapshots.has(handle)) throw new OutlookSettingsHostError('INVALID_SNAPSHOT');
    return snapshots.get(handle);
  }

  const host = Object.freeze({
    exportActive() { return structuredClone({ ...current, history: [] }); },
    exportHistory() { return structuredClone(current.history); },
    acceptHistory() { current = { ...current, history: [] }; },
    restoreActive(saved) {
      modeled(current.revision === 0 && snapshots.size === 0
        && Number.isSafeInteger(saved.revision) && saved.revision >= 0 && saved.revision <= LIMITS.revision
        && Array.isArray(saved.history) && saved.history.length === 0);
      current = { settings: validateSettings(saved.settings), revision: saved.revision, history: [] };
    },
    readback(args) { hostArguments(args); return view(); },
    history(args) { hostArguments(args); return structuredClone(current.history); },
    snapshot(args) {
      hostArguments(args);
      if (snapshots.size >= LIMITS.snapshots) throw new OutlookSettingsHostError('CAPACITY');
      const saved = { settings: structuredClone(current.settings), revision: current.revision };
      const handle = Object.freeze(Object.create(null));
      snapshots.set(handle, saved);
      return handle;
    },
    readSnapshot(args) {
      hostArguments(args, ['snapshot']);
      return view(recognized(args.snapshot));
    },
    restore(args) {
      hostArguments(args, ['snapshot', 'expected_revision'], ['signal']);
      const saved = recognized(args.snapshot);
      if (!Number.isSafeInteger(args.expected_revision) || args.expected_revision !== current.revision) {
        throw new OutlookSettingsHostError('REVISION_CONFLICT');
      }
      let candidate;
      let result;
      try {
        candidate = prepareCommit(saved.settings, 'host.restore', SETTINGS_FIELDS);
        result = view(candidate);
      } catch { throw new OutlookSettingsHostError('CAPACITY'); }
      let cancelled;
      try { cancelled = signalAborted(args.signal); }
      catch { throw new OutlookSettingsHostError('INVALID_ARGUMENTS'); }
      if (cancelled) throw new OutlookSettingsHostError('CANCELLED');
      current = candidate;
      return result;
    },
  });
  return Object.freeze({ transport, host });
}
