import { createHash, createHmac, randomBytes } from 'node:crypto';
import { isProxy } from 'node:util/types';
import { EnvironmentIncompleteError } from '../adapter/core.mjs';
import { fields, denseArray, scalarString, signalAborted } from '../adapter-v0.2/data.mjs';
import { createUnifiedUploadBackend } from './native-mail.mjs';
import { createOutlookAdapter } from './adapter.mjs';
import { createOutlookContactsBackend } from './contacts.mjs';
import { withContactQuery } from '../contacts-query-v0.2/query.mjs';
import { createOutlookSettingsBackend } from './settings.mjs';
import { validateBinding } from '../settings-v0.1/validation.mjs';
import { createOutlookAppointmentsBackend } from './calendar.mjs';
import { MEETING_TOOL_NAMES } from '../unified-v0.4/contract.mjs';
import { OWNER_CONTRACT } from './contract.mjs';

const executionKeys = ['principal_id', 'task_id', 'attempt_id'];
const domainKeys = ['principal_id', 'tenant_id', 'mailbox_id'];
const calendarKeys = [...domainKeys, 'calendar_id'];
const requestKeys = ['operationId', 'method', 'target', 'headers', 'body'];
const meetingTools = new Set(MEETING_TOOL_NAMES);
const contactOperations = new Set(['contact.list', 'contact.get', 'contact.create', 'contact.update', 'contact.delete']);
const settingsOperations = new Set(['mailbox_settings.get', 'mailbox_settings.update']);
const calendarOperations = new Set(['event.list', 'event.get', 'event.create', 'event.update', 'event.delete', 'event.instances']);
const MAX_BYTES = OWNER_CONTRACT.limits.journal_bytes;
const MAX_EVENTS = OWNER_CONTRACT.limits.journal_events;
const RESERVED_EVENT_BYTES = 1024;

export class OfficeTownOwnerError extends Error {
  constructor(code) { super(code); this.name = 'OfficeTownOwnerError'; this.code = code; }
}
function requireOwner(value, code = 'INVALID_ARGUMENTS') { if (!value) throw new OfficeTownOwnerError(code); }
const sha = value => createHash('sha256').update(JSON.stringify(value)).digest('hex');

// Host checkpoints are JSON, not executable objects or native snapshot handles.
// Walk descriptors before serialization: no getters, prototypes, proxies, holes,
// undefined, nonfinite numbers or toJSON hooks cross this boundary.
function dataCopy(value, maximum = MAX_BYTES) {
  let bytes = 0;
  function visit(item, depth) {
    requireOwner(depth <= 64);
    if (item === null || typeof item === 'boolean' || typeof item === 'number') {
      requireOwner(typeof item !== 'number' || (Number.isFinite(item) && !Object.is(item, -0)));
      bytes += 32;
      requireOwner(bytes <= maximum, 'CAPACITY');
      return item;
    }
    if (typeof item === 'string') {
      requireOwner(item.isWellFormed()); bytes += Buffer.byteLength(item) + 2;
      requireOwner(bytes <= maximum, 'CAPACITY'); return item;
    }
    requireOwner(typeof item === 'object' && !isProxy(item));
    bytes += 2;
    requireOwner(bytes <= maximum, 'CAPACITY');
    const descriptors = Object.getOwnPropertyDescriptors(item);
    if (Array.isArray(item)) {
      requireOwner(Object.getPrototypeOf(item) === Array.prototype && item.length <= MAX_EVENTS * 8
        && Reflect.ownKeys(descriptors).length === item.length + 1);
      return Array.from({ length: item.length }, (_, index) => {
        requireOwner(descriptors[index] && Object.hasOwn(descriptors[index], 'value'));
        return visit(descriptors[index].value, depth + 1);
      });
    }
    requireOwner(Object.getPrototypeOf(item) === Object.prototype && Reflect.ownKeys(descriptors).length <= 512);
    return Object.fromEntries(Reflect.ownKeys(descriptors).map(key => {
      requireOwner(typeof key === 'string' && Object.hasOwn(descriptors[key], 'value') && descriptors[key].enumerable);
      bytes += Buffer.byteLength(key) + 4; requireOwner(bytes <= maximum, 'CAPACITY');
      return [key, visit(descriptors[key].value, depth + 1)];
    }));
  }
  const result = visit(value, 0);
  requireOwner(Buffer.byteLength(JSON.stringify(result)) <= maximum, 'CAPACITY');
  return result;
}
function execution(value) {
  requireOwner(fields(value, executionKeys) && executionKeys.every(key => scalarString(value[key], 1, 256)));
  return Object.freeze(Object.fromEntries(executionKeys.map(key => [key, value[key]])));
}
const executionKey = value => JSON.stringify(execution(value));
const eventKeys = Object.freeze({
  open: ['kind', 'binding'], close: ['kind', 'binding'],
  call: ['kind', 'binding', 'name', 'args'], project: ['kind', 'effect', 'message'],
  project_calendar: ['kind', 'effect', 'projection'],
  advance: ['kind', 'submission_id', 'content'], upload_clock: ['kind', 'upload_now'],
  upload_maintain: ['kind'],
});
function validEvent(value) {
  return value !== null && typeof value === 'object' && typeof value.kind === 'string'
    && Object.hasOwn(eventKeys, value.kind) && fields(value, eventKeys[value.kind]);
}
const validHash = value => typeof value === 'string' && /^[0-9a-f]{64}$/.test(value);
const validCount = value => Number.isSafeInteger(value) && value >= 0;
function errorRecord(error) {
  return { name: typeof error?.name === 'string' ? error.name : 'Error',
    code: typeof error?.code === 'string' ? error.code : null,
    message: typeof error?.message === 'string' ? error.message : 'Operation rejected' };
}
function grantsCopy(value, allowed) {
  requireOwner(denseArray(value, allowed.length) && value.every(grant => allowed.includes(grant))
    && new Set(value).size === value.length, 'INVALID_CONFIGURATION');
  return Object.freeze([...value]);
}

function assemble(configuration, entropy) {
  const binding = execution(configuration.binding);
  const domainBinding = Object.freeze(validateBinding(configuration.settings.seed.binding));
  const contactBinding = validateBinding(configuration.contacts.seed.binding);
  const calendarBinding = Object.freeze({ ...configuration.calendar.seed.binding });
  requireOwner(fields(calendarBinding, calendarKeys) && calendarKeys.every(key => scalarString(calendarBinding[key], 1, 256))
    && domainBinding.principal_id === binding.principal_id
    && domainKeys.every(key => contactBinding[key] === domainBinding[key] && calendarBinding[key] === domainBinding[key]), 'INVALID_CONFIGURATION');
  const scopes = grantsCopy(configuration.mail.scopes, ['Mail.Read', 'Mail.ReadWrite', 'Mail.ReadBasic', 'Mail.Send']);
  const contactGrants = grantsCopy(configuration.contacts.grants, ['Contacts.Read', 'Contacts.ReadWrite']);
  const settingsGrants = grantsCopy(configuration.settings.grants, ['MailboxSettings.Read', 'MailboxSettings.ReadWrite']);
  const calendarGrants = grantsCopy(configuration.calendar.grants, ['Calendars.Read', 'Calendars.ReadWrite']);
  let entropyCount = 0;
  const ownerRandom = () => createHmac('sha256', Buffer.from(entropy, 'hex')).update(String(entropyCount++)).digest('hex');
  const mail = createUnifiedUploadBackend({ binding, mailbox_binding: domainBinding, scopes,
    world_id: configuration.world_id, owner_random: ownerRandom,
    seed_json: configuration.mail.seed_json, upload_now: configuration.mail.upload_now });
  const contacts = createOutlookContactsBackend({ seed: configuration.contacts.seed });
  const settings = createOutlookSettingsBackend({ seed: configuration.settings.seed });
  const calendar = createOutlookAppointmentsBackend({ seed: configuration.calendar.seed });
  const queriedContacts = withContactQuery(contacts.transport);
  const sessions = new Map();
  const mailArgs = () => ({ binding, mailbox_binding: domainBinding });

  function readState() {
    return { mail: mail.host.getState(mailArgs()),
      contacts: contacts.host.readback({ binding: domainBinding }),
      settings: settings.host.readback({ binding: domainBinding }),
      calendar: calendar.host.readback({ binding: calendarBinding }),
      uploads: mail.host.uploadState(mailArgs()), projections: mail.host.projections(mailArgs()) };
  }
  function open(actual) {
    requireOwner(actual.principal_id === binding.principal_id, 'BINDING_MISMATCH');
    const key = executionKey(actual);
    if (sessions.has(key)) return sessions.get(key);
    mail.host.authorizeSession({ ...mailArgs(), execution: actual });
    function route(operations, transport, selectedBinding, grants) {
      return (request, context) => {
        requireOwner(sessions.has(key) && fields(context, ['binding'], ['signal'])
          && executionKey(context.binding) === key && !signalAborted(context.signal)
          && fields(request, requestKeys) && operations.has(request.operationId), 'BINDING_MISMATCH');
        return transport(request, { binding: selectedBinding, grants, signal: context.signal });
      };
    }
    let adapter;
    try {
      adapter = createOutlookAdapter({ binding: actual, mailbox_binding: domainBinding, calendar_binding: calendarBinding, scopes,
        uploadOwner: mail.uploadOwner, mailTransport: mail.transport,
        contactsTransport: route(contactOperations, queriedContacts, domainBinding, contactGrants),
        settingsTransport: route(settingsOperations, settings.transport, domainBinding, settingsGrants),
        calendarTransport: route(calendarOperations, calendar.transport, calendarBinding, calendarGrants),
        meetingTransport() { throw new EnvironmentIncompleteError(); } });
    } catch (error) { mail.host.revokeSession({ ...mailArgs(), execution: actual }); throw error; }
    const session = { binding: actual, adapter };
    sessions.set(key, session);
    return session;
  }
  function close(actual) {
    const key = executionKey(actual), selected = sessions.get(key);
    if (!selected) return null;
    selected.adapter.close();
    mail.host.revokeSession({ ...mailArgs(), execution: actual });
    sessions.delete(key);
    return null;
  }
  function attachmentPayload(file) {
    let contentBytes = file.contentBytes;
    if (file.blob_ref) {
      const parts = [];
      for (let offset = 0; offset < file.size; offset += 131072) parts.push(mail.host.readBlobRange({ ...mailArgs(),
        expected: mail.host.getState(mailArgs()).expected, blob_id: file.blob_ref.blob_id,
        start: offset, length: Math.min(131072, file.size - offset) }));
      contentBytes = Buffer.concat(parts).toString('base64');
    }
    const result = { '@odata.type': file['@odata.type'], name: file.name, contentBytes,
      contentType: file.contentType, isInline: file.isInline };
    if (file.contentId !== null) result.contentId = file.contentId;
    return result;
  }
  function submissions() {
    const state = mail.host.getState(mailArgs()).state;
    return state.submissions.map(submission => {
      let payload;
      if (submission.accepted_message) {
        const message = submission.accepted_message;
        payload = Object.fromEntries(['subject', 'body', 'from', 'toRecipients', 'ccRecipients', 'bccRecipients', 'replyTo', 'conversationId']
          .map(key => [key, message[key]]));
        payload.attachments = submission.accepted_attachments.map(attachmentPayload);
      } else {
        const reply = submission.kind === 'reply', mime = submission.reply_format === 'mime';
        const subject = (submission.kind === 'forward' ? 'FW: ' : 'RE: ') + submission.source_message.subject;
        payload = { subject, body: reply ? (mime ? submission.request.body : Object.hasOwn(submission.request, 'comment')
          ? { contentType: 'text', content: submission.request.comment } : submission.request.message.body)
          : submission.action_body,
        from: state.mailbox_from, toRecipients: reply ? submission.reply_to_recipients : submission.action_to_recipients,
        ccRecipients: mime ? submission.request.ccRecipients : reply ? [] : submission.action_cc_recipients,
        bccRecipients: mime ? submission.request.bccRecipients : [], replyTo: mime ? submission.request.replyTo : [],
        conversationId: submission.conversationId ?? submission.source_message.conversationId,
        attachments: (submission.kind === 'forward' ? submission.source_attachments : mime ? submission.reply_attachments : []).map(attachmentPayload) };
        if (mime) payload.subject = submission.request.subject;
      }
      return structuredClone({ ...submission, payload });
    });
  }
  function advance(id, content) {
    requireOwner(content === null || (fields(content, [], ['reply_content', 'action_content'])
      && !(Object.hasOwn(content, 'reply_content') && Object.hasOwn(content, 'action_content'))));
    const submission = submissions().find(value => value.submission_id === id);
    requireOwner(submission, 'INVALID_SUBMISSION');
    if (submission.stage === 'transport_assumed_responsibility') return mail.host.readback(mailArgs());
    let selected = content;
    if (selected === null) {
      selected = submission.kind === 'reply' && submission.reply_format !== 'mime'
        ? { reply_content: { subject: submission.payload.subject, body: submission.payload.body } }
        : ['reply_all', 'forward'].includes(submission.kind) ? { action_content: { subject: submission.payload.subject } } : {};
    }
    return mail.host.advanceSubmission({ ...selected, ...mailArgs(), submission_id: id,
      expected: mail.host.getState(mailArgs()).expected });
  }
  async function apply(event) {
    if (event.kind === 'call') {
      const selected = sessions.get(executionKey(event.binding));
      requireOwner(selected && !meetingTools.has(event.name), 'SESSION_CLOSED');
      return selected.adapter.callTool(event.name, event.args);
    }
    return applySync(event);
  }
  function applySync(event) {
    switch (event.kind) {
      case 'open': open(execution(event.binding)); return null;
      case 'close': return close(event.binding);
      case 'project': return mail.host.projectInbound({ ...mailArgs(), effect: event.effect, message: event.message });
      case 'project_calendar':
        requireOwner(event.effect?.world_id === configuration.world_id, 'BINDING_MISMATCH');
        return calendar.host.projectMeeting({ binding: calendarBinding, effect: event.effect, projection: event.projection });
      case 'advance': return advance(event.submission_id, event.content);
      case 'upload_clock': return mail.host.advanceUploadClock({ ...mailArgs(), expected: mail.host.getState(mailArgs()).expected, upload_now: event.upload_now });
      case 'upload_maintain': return mail.host.maintainUploads({ ...mailArgs(), expected: mail.host.getState(mailArgs()).expected });
      default: throw new OfficeTownOwnerError('INVALID_EVENT');
    }
  }
  return { binding, domainBinding, calendarBinding, sessions, open, close, readState, submissions, apply, applySync,
    exportActive() {
      return { mail: mail.host.exportActive(), contacts: contacts.host.exportActive(),
        settings: settings.host.exportActive(), calendar: calendar.host.exportActive(),
        bindings: [...sessions.values()].map(value => value.binding), entropy_count: entropyCount };
    },
    exportHistory() { return { mail: mail.host.exportHistory(), contacts: contacts.host.exportHistory(),
      settings: settings.host.exportHistory(), calendar: calendar.host.exportHistory() }; },
    acceptHistory() { for (const backend of [mail, contacts, settings, calendar]) backend.host.acceptHistory(); },
    restoreActive(saved) {
      requireOwner(sessions.size === 0 && validCount(saved.entropy_count), 'INVALID_CHECKPOINT');
      for (const [name, backend] of Object.entries({ mail, contacts, settings, calendar })) backend.host.restoreActive(saved[name]);
      entropyCount = saved.entropy_count;
      for (const actual of saved.bindings) open(execution(actual));
    },
    entropyCount: () => entropyCount,
    projectionCount: () => mail.host.projectionCount(),
    closeAll() { for (const value of [...sessions.values()]) close(value.binding); } };
}

export function createOfficeTownOutlookOwner(input) {
  const configuration = dataCopy(input);
  requireOwner(fields(configuration, OWNER_CONTRACT.configuration)
    && scalarString(configuration.world_id, 1, 256)
    && fields(configuration.mail, ['scopes', 'seed_json', 'upload_now'])
    && fields(configuration.contacts, ['seed', 'grants']) && fields(configuration.settings, ['seed', 'grants'])
    && fields(configuration.calendar, ['seed', 'grants']), 'INVALID_CONFIGURATION');
  const configurationHash = sha(configuration);
  let entropy = randomBytes(32).toString('hex');
  let runtime = assemble(configuration, entropy);
  let journal = [], journalBytes = 2, historyCount = 0, busy = false, closed = false, poisoned = false, epoch = 0;
  const shells = new Map();
  function available() { requireOwner(!closed && !poisoned, 'OWNER_FENCED'); requireOwner(!busy, 'OWNER_BUSY'); }
  function prepare(event) {
    available();
    const selected = dataCopy(event);
    requireOwner(validEvent(selected), 'INVALID_EVENT');
    requireOwner(journal.length < MAX_EVENTS
      && journalBytes + Buffer.byteLength(JSON.stringify(selected)) + RESERVED_EVENT_BYTES <= MAX_BYTES, 'CAPACITY');
    return selected;
  }
  function finish(event, outcome) {
    try {
      const record = { event, outcome_sha256: sha(outcome), state_sha256: sha(runtime.readState()), entropy_count: runtime.entropyCount() };
      const bytes = Buffer.byteLength(JSON.stringify(record)) + 1;
      requireOwner(journalBytes + bytes <= MAX_BYTES, 'CAPACITY');
      journal.push(record); journalBytes += bytes;
    } catch (error) { poisoned = true; throw error; }
  }
  function sync(event) {
    const selected = prepare(event);
    let value, failure;
    try { value = runtime.applySync(selected); } catch (error) { failure = error; }
    finish(selected, failure ? { error: errorRecord(failure) } : { value });
    if (failure) throw failure;
    return value;
  }
  async function call(event, options) {
    requireOwner(fields(options, [], ['signal']));
    if (signalAborted(options.signal)) throw new OfficeTownOwnerError('CANCELLED');
    const selected = prepare(event);
    busy = true;
    let value, failure;
    try {
      // Local backends have no remote transport. After admission the call is
      // allowed to settle; a client timeout must recover its operation receipt.
      try { value = await runtime.apply(selected); } catch (error) { failure = error; }
      finish(selected, failure ? { error: errorRecord(failure) } : { value });
      if (failure) throw failure;
      return value;
    } finally { busy = false; }
  }
  function openSession(value) {
    available();
    const actual = execution(value), key = executionKey(actual);
    requireOwner(actual.principal_id === runtime.binding.principal_id, 'BINDING_MISMATCH');
    if (shells.has(key)) return shells.get(key);
    if (!runtime.sessions.has(key)) sync({ kind: 'open', binding: actual });
    const issuedEpoch = epoch;
    let revoked = false;
    function live() { requireOwner(!closed && !poisoned && !revoked && issuedEpoch === epoch && runtime.sessions.has(key), 'SESSION_CLOSED'); }
    const shell = Object.freeze({ binding: actual,
      listTools() { live(); return { tools: runtime.sessions.get(key).adapter.listTools().tools.filter(tool => !meetingTools.has(tool.name)) }; },
      callTool(name, args, options = {}) { live(); requireOwner(!meetingTools.has(name), 'TOOL_DISABLED'); return call({ kind: 'call', binding: actual, name, args }, options); },
      close() { if (revoked || issuedEpoch !== epoch || closed) return; live(); sync({ kind: 'close', binding: actual }); revoked = true; shells.delete(key); },
    });
    shells.set(key, shell);
    return shell;
  }
  const host = Object.freeze({
    capacity() {
      function quota(used, limit) { return { used, limit, remaining: limit - used }; }
      return { journal_events: quota(journal.length, MAX_EVENTS), journal_bytes: quota(journalBytes, MAX_BYTES),
        inbound_effects: quota(runtime.projectionCount(), OWNER_CONTRACT.limits.inbound_effects),
        fenced: closed || poisoned, busy };
    },
    readState() { available(); return runtime.readState(); },
    submissions() { available(); return runtime.submissions(); },
    projectInbound(effect, message) { return sync({ kind: 'project', effect, message }); },
    projectCalendar(effect, projection) { return sync({ kind: 'project_calendar', effect, projection }); },
    advanceSubmission(submission_id, content = null) { return sync({ kind: 'advance', submission_id, content }); },
    advanceUploadClock(upload_now) { return sync({ kind: 'upload_clock', upload_now }); },
    maintainUploads() { return sync({ kind: 'upload_maintain' }); },
    exportHistory() { available(); return { first_event: historyCount + 1, journal: structuredClone(journal), native: runtime.exportHistory() }; },
    acceptHistory() {
      available();
      const count = historyCount + journal.length;
      requireOwner(Number.isSafeInteger(count), 'CAPACITY');
      runtime.acceptHistory(); historyCount = count; journal = []; journalBytes = 2;
    },
    exportDurable() {
      available();
      const active = runtime.exportActive();
      const payload = { version: OWNER_CONTRACT.version, configuration_sha256: configurationHash, entropy,
        active, history_count: historyCount + journal.length, state_sha256: sha(active), entropy_count: runtime.entropyCount() };
      return { ...payload, sha256: sha(payload) };
    },
    async restoreDurable(document) {
      available();
      requireOwner(epoch === 0 && journal.length === 0 && shells.size === 0 && runtime.sessions.size === 0,
        'RESTORE_REQUIRES_PRISTINE_OWNER');
      busy = true;
      let candidate;
      try {
      const saved = dataCopy(document, 128 * 1024 * 1024);
      requireOwner(fields(saved, ['version', 'configuration_sha256', 'entropy', 'active', 'history_count',
        'state_sha256', 'entropy_count', 'sha256']) && saved.version === OWNER_CONTRACT.version
        && saved.configuration_sha256 === configurationHash && validHash(saved.entropy)
        && validCount(saved.history_count) && validCount(saved.entropy_count), 'INVALID_CHECKPOINT');
      const { sha256, ...payload } = saved;
      requireOwner(sha(payload) === sha256 && sha(saved.active) === saved.state_sha256, 'INVALID_CHECKPOINT');
      candidate = assemble(configuration, saved.entropy);
      candidate.restoreActive(saved.active);
      requireOwner(sha(candidate.exportActive()) === saved.state_sha256
        && candidate.entropyCount() === saved.entropy_count, 'ACTIVE_STATE_DIVERGENCE');
      const previous = runtime;
      runtime = candidate; entropy = saved.entropy; historyCount = saved.history_count; epoch += 1;
      try { previous.closeAll(); } catch { /* Detached owner has no authority. */ }
      return { restored: true, events: historyCount, epoch,
        active_bindings: [...runtime.sessions.values()].map(value => ({ ...value.binding })) };
      } finally {
        if (candidate && candidate !== runtime) {
          try { candidate.closeAll(); } catch { /* Unpublished candidate. */ }
        }
        busy = false;
      }
    },
    async restoreLegacyDurable(document) {
      available();
      requireOwner(epoch === 0 && journal.length === 0 && shells.size === 0 && runtime.sessions.size === 0,
        'RESTORE_REQUIRES_PRISTINE_OWNER');
      busy = true;
      let candidate;
      try {
        const saved = dataCopy(document, MAX_BYTES + 1048576);
        requireOwner(fields(saved, ['version', 'configuration_sha256', 'entropy', 'journal', 'state_sha256', 'entropy_count', 'sha256'])
          && saved.version === 'outlook-officetown-owner-0.3' && saved.configuration_sha256 === configurationHash
          && validHash(saved.entropy) && validHash(saved.sha256) && validHash(saved.state_sha256)
          && validCount(saved.entropy_count)
          && Array.isArray(saved.journal) && saved.journal.length <= MAX_EVENTS, 'INVALID_CHECKPOINT');
        const { sha256, ...payload } = saved;
        requireOwner(sha(payload) === sha256, 'INVALID_CHECKPOINT');
        candidate = assemble(configuration, saved.entropy);
        for (const record of saved.journal) {
          requireOwner(fields(record, ['event', 'outcome_sha256', 'state_sha256', 'entropy_count'])
            && validEvent(record.event) && validHash(record.outcome_sha256) && validHash(record.state_sha256)
            && validCount(record.entropy_count), 'INVALID_CHECKPOINT');
          let value, failure;
          try { value = await candidate.apply(record.event); } catch (error) { failure = error; }
          requireOwner(sha(failure ? { error: errorRecord(failure) } : { value }) === record.outcome_sha256
            && sha(candidate.readState()) === record.state_sha256 && candidate.entropyCount() === record.entropy_count, 'REPLAY_DIVERGENCE');
        }
        requireOwner(sha(candidate.readState()) === saved.state_sha256 && candidate.entropyCount() === saved.entropy_count, 'REPLAY_DIVERGENCE');
        const nextBytes = Buffer.byteLength(JSON.stringify(saved.journal));
        requireOwner(nextBytes <= MAX_BYTES, 'CAPACITY');
        const previous = runtime;
        runtime = candidate; entropy = saved.entropy; journal = saved.journal; journalBytes = nextBytes;
        epoch += 1; shells.clear();
        // Old adapters are never reachable again. Close after the complete swap.
        try { previous.closeAll(); } catch { /* Detached old owner cannot regain authority. */ }
        return { restored: true, events: journal.length, epoch,
          active_bindings: [...runtime.sessions.values()].map(session => ({ ...session.binding })) };
      } finally {
        if (candidate && candidate !== runtime) {
          try { candidate.closeAll(); } catch { /* Unpublished candidate never becomes authoritative. */ }
        }
        busy = false;
      }
    },
  });
  return Object.freeze({ world_id: configuration.world_id, binding: runtime.binding,
    domainBinding: runtime.domainBinding, calendarBinding: runtime.calendarBinding, openSession, host,
    close() {
      if (closed) return;
      requireOwner(!busy, 'OWNER_BUSY');
      closed = true; epoch += 1; shells.clear();
      runtime.closeAll();
    } });
}
