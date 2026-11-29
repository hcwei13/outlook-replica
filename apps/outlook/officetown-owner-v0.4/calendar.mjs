import { Buffer } from 'node:buffer';
import { createHash } from 'node:crypto';
import { EnvironmentIncompleteError } from '../adapter/core.mjs';
import {
  ordinaryRecord, denseArray, scalarString, copyNativeBytes, validateNativeSignal, checkAbort,
} from '../cc-common-v0.1/data.mjs';
import { parseStrictJson } from '../cc-common-v0.1/json.mjs';
import {
  PROFILE, LIMITS, BINDING_FIELDS, WRITABLE_FIELDS, MASTER_WRITABLE_FIELDS, EVENT_FIELDS, RECURRENCE_LIMITS,
} from '../calendar-unified-v0.1/profile.mjs';
import { timeValue, childTimePair, instancesTarget, createRecurrenceContext } from '../calendar-unified-v0.1/recurrence.mjs';

const collection = '/v1.0/me/calendar/events';
// Absolute end assertions reject final line terminators, too.
const idPattern = /^[A-Za-z0-9_-]{1,128}(?![\s\S])/;
const meetingPrefix = 'ot-meeting-';
const identityPattern = /^[A-Za-z0-9][A-Za-z0-9_.:-]{0,255}(?![\s\S])/;
const meetingScope = ['world_id', 'tenant_id', 'meeting_id', 'principal_id'];
const meetingBase = ['id', 'organizer', 'version', 'status', 'principal_id'];
const meetingDetails = ['subject', 'body', 'start', 'end'];
const replyFields = ['response', 'reply_sequence'];
// Match the shared Python str.strip contract, not ECMAScript trim: U+FEFF is
// valid content, while U+001C–U+001F and U+0085 are whitespace in that authority.
const meetingNonWhitespace = /[^\t-\r\u001c-\u0020\u0085\u00a0\u1680\u2000-\u200a\u2028\u2029\u202f\u205f\u3000]/u;
const operations = new Map([
  ['event.list', { method: 'GET', item: false, read: true }],
  ['event.get', { method: 'GET', item: true, read: true }],
  ['event.instances', { method: 'GET', item: true, read: true }],
  ['event.create', { method: 'POST', item: false, read: false }],
  ['event.update', { method: 'PATCH', item: true, read: false }],
  ['event.delete', { method: 'DELETE', item: true, read: false }],
]);

function requireModeled(condition) {
  if (!condition) throw new TypeError();
}

// Host-local metadata is explicitly named: these are not Graph eventMessage
// semantics. Full private participant views, including terminal tombstones,
// are authenticated as part of the ordinary native calendar state.
function canonical(value) {
  if (Array.isArray(value)) return value.map(canonical);
  if (value !== null && typeof value === 'object') {
    return Object.fromEntries(Object.keys(value).sort().map(key => [key, canonical(value[key])]));
  }
  return value;
}
const stable = value => JSON.stringify(canonical(value));
const digest = value => createHash('sha256').update(stable(value)).digest('hex');
const identity = value => typeof value === 'string' && identityPattern.test(value);
const meetingId = scope => meetingPrefix + digest(meetingScope.map(key => scope[key]));

function replyValue(value) {
  requireModeled(['not_responded', 'accept', 'tentative', 'decline'].includes(value.response)
    && Number.isSafeInteger(value.reply_sequence) && value.reply_sequence >= 0
    && (value.response === 'not_responded') === (value.reply_sequence === 0));
  return { response: value.response, reply_sequence: value.reply_sequence };
}

function meetingTime(value) {
  requireModeled(typeof value === 'string' && /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}Z(?![\s\S])/.test(value));
  return timeValue({ dateTime: value.slice(0, -1) + '.0000000', timeZone: 'UTC' });
}

function meetingView(value) {
  requireModeled(value !== null && typeof value === 'object');
  const terminal = ['removed', 'cancelled'].includes(value.status);
  const organizer = value.principal_id === value.organizer;
  requireModeled(ordinaryRecord(value, { required: terminal ? meetingBase
    : [...meetingBase, ...meetingDetails, ...(organizer ? ['attendees'] : replyFields)] })
    && identity(value.id) && identity(value.organizer) && identity(value.principal_id)
    && Number.isSafeInteger(value.version) && value.version >= 1
    && (terminal || value.status === 'active')
    && !(value.status === 'removed' && organizer));
  if (!terminal) {
    requireModeled(scalarString(value.subject, { min: 1, max: 512 }) && meetingNonWhitespace.test(value.subject)
      && !value.subject.includes('\0') && Buffer.byteLength(value.subject) <= 512
      && scalarString(value.body, { max: 8192 }) && !value.body.includes('\0')
      && Buffer.byteLength(value.body) <= 8192);
    requireModeled(meetingTime(value.start).dateTime < meetingTime(value.end).dateTime);
    if (organizer) {
      requireModeled(denseArray(value.attendees, 63) && value.attendees.length >= 1);
      const seen = new Set();
      for (const attendee of value.attendees) {
        requireModeled(ordinaryRecord(attendee, { required: ['principal_id', ...replyFields] })
          && identity(attendee.principal_id) && attendee.principal_id !== value.organizer
          && !seen.has(attendee.principal_id));
        seen.add(attendee.principal_id);
        replyValue(attendee);
      }
      requireModeled(value.attendees.every((attendee, index) => index === 0
        || value.attendees[index - 1].principal_id < attendee.principal_id));
    } else replyValue(value);
  }
  return canonical(value);
}

function meetingEntry(value, binding) {
  requireModeled(ordinaryRecord(value, { required: ['event_id', ...meetingScope, 'projection'] })
    && meetingScope.every(key => identity(value[key]))
    && value.tenant_id === binding.tenant_id && value.principal_id === binding.principal_id
    && value.event_id === meetingId(value));
  const projection = meetingView(value.projection);
  requireModeled(projection.id === value.meeting_id && projection.principal_id === value.principal_id);
  return { event_id: value.event_id, ...Object.fromEntries(meetingScope.map(key => [key, value[key]])), projection };
}

function meetingPresent(entry) {
  return entry.projection.status === 'active' && entry.projection.response !== 'decline';
}

function meetingEvent(entry) {
  const value = entry.projection;
  return { ...projection(entry.event_id, { subject: value.subject,
    body: { contentType: 'text', content: value.body }, start: meetingTime(value.start), end: meetingTime(value.end),
    location: { displayName: '' }, recurrence: null }),
  officeTownMeeting: { contract: 'officetown.meeting-calendar.v1', ...entry } };
}

function monotonicMeeting(previous, next) {
  requireModeled(next.version >= previous.version && next.organizer === previous.organizer
    && !(previous.status === 'cancelled' && stable(previous) !== stable(next)));
  if (next.version !== previous.version) return;
  const withoutReplies = value => Object.fromEntries(Object.entries(value)
    .filter(([key]) => !['attendees', ...replyFields].includes(key)));
  requireModeled(stable(withoutReplies(previous)) === stable(withoutReplies(next)));
  if (next.status !== 'active') return;
  const before = previous.attendees ?? [previous];
  const after = next.attendees ?? [next];
  requireModeled(before.length === after.length);
  for (let index = 0; index < before.length; index += 1) {
    requireModeled(before[index].principal_id === after[index].principal_id
      && after[index].reply_sequence >= before[index].reply_sequence
      && (after[index].reply_sequence !== before[index].reply_sequence
        || after[index].response === before[index].response));
  }
}

// Only closed, detached internal data reaches this serializer. Check each
// compact JSON chunk before retaining it; never build an over-limit whole body,
// state, or duplicated frame and then discover its size.
function boundedJson(value, limit, collect = true) {
  let bytes = 0;
  const chunks = collect ? [] : null;
  function append(chunk) {
    bytes += Buffer.byteLength(chunk, 'utf8');
    requireModeled(bytes <= limit);
    if (chunks) chunks.push(chunk);
  }
  function visit(item) {
    if (item === null || typeof item !== 'object') {
      const chunk = JSON.stringify(item);
      requireModeled(typeof chunk === 'string');
      append(chunk);
    } else if (Array.isArray(item)) {
      append('[');
      for (let index = 0; index < item.length; index += 1) {
        if (index > 0) append(',');
        visit(item[index]);
      }
      append(']');
    } else {
      append('{');
      const keys = Object.keys(item);
      for (let index = 0; index < keys.length; index += 1) {
        if (index > 0) append(',');
        append(JSON.stringify(keys[index]));
        append(':');
        visit(item[keys[index]]);
      }
      append('}');
    }
  }
  visit(value);
  return { bytes, text: chunks ? chunks.join('') : undefined };
}

const encoder = new TextEncoder();
const worstCaseId = '\u0000'.repeat(256);

// Each candidate checks its body once and its actual duplicated result frame
// once, including LF. NE1 encodes native empty DELETE bytes as UTF-8 "".
function successResponse(status, payload) {
  const headers = status === 204 ? [] : [{ name: 'Content-Type', value: 'application/json' }];
  const bodyText = status === 204 ? '' : boundedJson(payload, 131072).text;
  const envelope = { kind: 'http', status, headers,
    body: { encoding: 'utf8', data: bodyText } };
  const result = {
    content: [{ type: 'text', text: boundedJson(envelope, 262143).text }],
    structuredContent: envelope, isError: false,
  };
  boundedJson({ jsonrpc: '2.0', id: worstCaseId, result }, 262143, false);
  return { status, headers, body: encoder.encode(bodyText) };
}

function boundary(action) {
  return (...args) => {
    try { return action(...args); }
    catch { throw new EnvironmentIncompleteError(); }
  };
}

function bindingValue(value) {
  requireModeled(ordinaryRecord(value, { required: BINDING_FIELDS }));
  const result = {};
  for (const key of BINDING_FIELDS) {
    requireModeled(scalarString(value[key], { min: 1, max: 256 }));
    result[key] = value[key];
  }
  return result;
}

function bodyValue(value) {
  requireModeled(ordinaryRecord(value, { required: ['contentType', 'content'] })
    && value.contentType === 'html' && scalarString(value.content, { max: 4096 }));
  return { contentType: 'html', content: value.content };
}

function locationValue(value) {
  requireModeled(ordinaryRecord(value, { required: ['displayName'] })
    && scalarString(value.displayName, { max: 256 }));
  return { displayName: value.displayName };
}

function writableValues(value, previous, recurrenceContext) {
  requireModeled(ordinaryRecord(value, {
    required: previous ? [] : ['subject', 'start', 'end'],
    optional: previous
      ? (previous.type === 'seriesMaster' ? MASTER_WRITABLE_FIELDS : WRITABLE_FIELDS)
      : ['body', 'location', 'recurrence'],
  }) && Object.keys(value).length > 0);
  const selected = key => Object.hasOwn(value, key) ? value[key] : previous?.[key];
  const subject = selected('subject');
  requireModeled(scalarString(subject, { max: 512 }));
  // Defaults apply only to omission, never to a supplied null/undefined value.
  const body = Object.hasOwn(value, 'body') || previous
    ? bodyValue(selected('body')) : { contentType: 'html', content: '' };
  const start = timeValue(selected('start'));
  const end = timeValue(selected('end'));
  requireModeled(start.timeZone === end.timeZone && start.dateTime < end.dateTime);
  const location = Object.hasOwn(value, 'location') || previous
    ? locationValue(selected('location')) : { displayName: '' };
  let recurrence = null;
  if (previous?.type === 'seriesMaster') {
    recurrence = recurrenceContext.recurrenceValue(previous.recurrence, start, end);
  } else if (Object.hasOwn(value, 'recurrence')) {
    recurrence = recurrenceContext.recurrenceValue(value.recurrence, start, end);
  }
  requireModeled(recurrence !== null || start.timeZone === 'UTC');
  return { subject, body, start, end, location, recurrence };
}

function projection(id, writable) {
  return {
    id, subject: writable.subject, body: writable.body, start: writable.start, end: writable.end,
    location: writable.location, locations: [{ displayName: writable.location.displayName }],
    type: writable.recurrence === null ? 'singleInstance' : 'seriesMaster',
    isAllDay: false, isDraft: false, isOnlineMeeting: false,
    attendees: [], recurrence: writable.recurrence,
  };
}

function eventValue(value, freshSeed, recurrenceContext) {
  requireModeled(ordinaryRecord(value, { required: EVENT_FIELDS }));
  requireModeled(typeof value.id === 'string' && idPattern.test(value.id)
    && (!freshSeed || (!value.id.startsWith('cc-e1-') && !value.id.startsWith('cr-nd1-s-'))));
  const master = value.type === 'seriesMaster';
  requireModeled((master ? !freshSeed : value.type === 'singleInstance' && value.recurrence === null)
    && value.isAllDay === false && value.isDraft === false && value.isOnlineMeeting === false
    && denseArray(value.attendees, 0) && denseArray(value.locations, 1) && value.locations.length === 1);
  const writable = {};
  for (const key of WRITABLE_FIELDS) writable[key] = value[key];
  if (master) writable.recurrence = value.recurrence;
  const checked = writableValues(writable, undefined, recurrenceContext);
  const location = locationValue(value.locations[0]);
  requireModeled(location.displayName === checked.location.displayName);
  return projection(value.id, checked);
}

// An override records presence, including equal-value edits. Do not compact it
// against the current master: a later master edit must preserve that choice.
function overrideValue(value) {
  requireModeled(ordinaryRecord(value, { optional: WRITABLE_FIELDS })
    && Object.keys(value).length > 0
    && Object.hasOwn(value, 'start') === Object.hasOwn(value, 'end'));
  const result = {};
  if (Object.hasOwn(value, 'subject')) {
    requireModeled(scalarString(value.subject, { max: 512 }));
    result.subject = value.subject;
  }
  if (Object.hasOwn(value, 'body')) result.body = bodyValue(value.body);
  if (Object.hasOwn(value, 'start')) {
    const pair = childTimePair(value.start, value.end);
    result.start = pair.start;
    result.end = pair.end;
  }
  if (Object.hasOwn(value, 'location')) result.location = locationValue(value.location);
  return result;
}

function exceptionsValue(value, events) {
  requireModeled(denseArray(value, LIMITS.events * RECURRENCE_LIMITS.occurrences));
  const masters = new Map(events.filter(event => event.type === 'seriesMaster')
    .map(event => [event.id, event]));
  const seen = new Map();
  const exceptions = value.map(entry => {
    requireModeled(ordinaryRecord(entry, {
      required: ['seriesMasterId', 'ordinal', 'kind'], optional: ['overrides'],
    }));
    const master = masters.get(entry.seriesMasterId);
    requireModeled(master !== undefined && Number.isInteger(entry.ordinal)
      && entry.ordinal >= 1 && entry.ordinal <= master.recurrence.range.numberOfOccurrences);
    const ordinals = seen.get(master.id) ?? new Set();
    requireModeled(!ordinals.has(entry.ordinal));
    ordinals.add(entry.ordinal);
    seen.set(master.id, ordinals);
    if (entry.kind === 'cancelled') {
      requireModeled(!Object.hasOwn(entry, 'overrides'));
      return { seriesMasterId: master.id, ordinal: entry.ordinal, kind: 'cancelled' };
    }
    requireModeled(entry.kind === 'override' && Object.hasOwn(entry, 'overrides'));
    return { seriesMasterId: master.id, ordinal: entry.ordinal, kind: 'override',
      overrides: overrideValue(entry.overrides) };
  });
  exceptions.sort((left, right) => left.seriesMasterId < right.seriesMasterId ? -1
    : left.seriesMasterId > right.seriesMasterId ? 1 : left.ordinal - right.ordinal);
  return exceptions;
}

// Only normalized entries enter this transient index; each slot has at most
// one overlay, independent of the order in which writes originally arrived.
function indexExceptions(exceptions) {
  const index = new Map();
  for (const entry of exceptions) {
    if (!index.has(entry.seriesMasterId)) index.set(entry.seriesMasterId, new Map());
    index.get(entry.seriesMasterId).set(entry.ordinal, entry);
  }
  return index;
}

function preflightChildren(children) {
  successResponse(200, { value: children });
  for (const child of children) successResponse(200, child);
}

function stateValue(value, fixedBinding, recurrenceContext, freshSeed = false) {
  requireModeled(ordinaryRecord(value, { required: ['binding', 'events', 'exceptions'], optional: ['meeting_projections'] }));
  const binding = bindingValue(value.binding);
  requireModeled(BINDING_FIELDS.every(key => binding[key] === fixedBinding[key])
    && denseArray(value.events, LIMITS.events));
  // Reject excess stored events before traversing any recurrence.
  const hasMeetings = Object.hasOwn(value, 'meeting_projections');
  requireModeled(!freshSeed || !hasMeetings);
  requireModeled(!hasMeetings || denseArray(value.meeting_projections, LIMITS.events));
  const meetings = (value.meeting_projections ?? []).map(entry => meetingEntry(entry, fixedBinding));
  requireModeled(new Set(meetings.map(entry => entry.event_id)).size === meetings.length);
  meetings.sort((a, b) => a.event_id < b.event_id ? -1 : a.event_id > b.event_id ? 1 : 0);
  const managed = new Map(meetings.map(entry => [entry.event_id, entry]));
  const events = value.events.map(event => {
    const entry = managed.get(event?.id);
    if (!entry) return eventValue(event, freshSeed, recurrenceContext);
    requireModeled(meetingPresent(entry) && stable(event) === stable(meetingEvent(entry)));
    return meetingEvent(entry);
  });
  requireModeled(new Set(events.map(event => event.id)).size === events.length);
  for (const entry of meetings) requireModeled(events.some(event => event.id === entry.event_id) === meetingPresent(entry));
  events.sort((left, right) => left.id < right.id ? -1 : left.id > right.id ? 1 : 0);
  const exceptions = exceptionsValue(value.exceptions, events);
  const state = { binding, events, exceptions };
  // Preserve exact predecessor bytes when the feature has never been used.
  if (hasMeetings) state.meeting_projections = meetings;
  const bytes = boundedJson(state, LIMITS.stateBytes, false).bytes;
  const index = indexExceptions(exceptions);
  successResponse(200, { value: events });
  for (const event of events) {
    successResponse(200, event);
    if (event.type === 'seriesMaster') {
      // Original children retain their full capacity requirement even if all
      // are cancelled. Effective children can grow through escaped overrides.
      preflightChildren(recurrenceContext.expandInstances(event));
      preflightChildren(recurrenceContext.expandInstances(event, undefined, index.get(event.id)));
    }
  }
  return { state, bytes };
}

function resolveEvent(state, targetId, recurrenceContext) {
  const stored = state.events.find(event => event.id === targetId);
  if (stored) return { event: stored };
  const master = state.events.find(event => event.type === 'seriesMaster'
    && targetId.startsWith(event.id + '-o-'));
  if (!master) return undefined;
  const ordinal = Number(targetId.slice(master.id.length + 3));
  if (!Number.isInteger(ordinal) || ordinal < 1
      || ordinal > master.recurrence.range.numberOfOccurrences
      || targetId !== master.id + '-o-' + ordinal) return undefined;
  const slots = indexExceptions(state.exceptions).get(master.id);
  const event = recurrenceContext.expandInstances(master, undefined, slots).find(child => child.id === targetId);
  // Tombstones deliberately have no live target, including for repeated DELETE.
  return event ? { event, master, ordinal } : undefined;
}

function replaceException(exceptions, entry) {
  return [...exceptions.filter(value => value.seriesMasterId !== entry.seriesMasterId
    || value.ordinal !== entry.ordinal), entry];
}

export const createOutlookAppointmentsBackend = boundary(configuration => {
  requireModeled(ordinaryRecord(configuration, { required: ['seed'] }));
  const seed = configuration.seed;
  requireModeled(ordinaryRecord(seed, { required: ['binding', 'events'] }));
  const recurrenceContext = createRecurrenceContext();
  const issuer = Object.freeze(Object.create(null));
  const profileId = PROFILE.id;
  const profileVersion = PROFILE.version;
  const rulePin = Object.freeze({ id: PROFILE.rulePin.id, sha256: PROFILE.rulePin.sha256,
    bytes: PROFILE.rulePin.bytes });
  const fixedBinding = Object.freeze(bindingValue(seed.binding));
  const initial = stateValue({ binding: seed.binding, events: seed.events, exceptions: [] },
    fixedBinding, recurrenceContext, true);
  let current = { state: initial.state, stateBytes: initial.bytes, revision: 0,
    next_id: 1, history: [], historyEntryBytes: [] };
  let snapshots = { records: new Map(), bytes: 0 };

  function checkBinding(value) {
    const binding = bindingValue(value);
    requireModeled(BINDING_FIELDS.every(key => binding[key] === fixedBinding[key]));
  }

  function view(source = current) {
    return {
      profile_id: profileId, profile_version: profileVersion, state: structuredClone(source.state),
      revision: source.revision, next_id: source.next_id, history: structuredClone(source.history),
    };
  }

  function prepareCommit(state, operationId, targetId, nextId = current.next_id) {
    requireModeled(current.revision < Number.MAX_SAFE_INTEGER && current.history.length < LIMITS.history);
    requireModeled(Number.isSafeInteger(nextId) && nextId >= 1 && nextId <= Number.MAX_SAFE_INTEGER);
    const after = stateValue(state, fixedBinding, recurrenceContext);
    const revision = current.revision + 1;
    const metadata = { revision, operationId, targetId };
    const entry = { ...metadata, before: structuredClone(current.state), after: structuredClone(after.state) };
    // Canonical full-state byte charges survive only in private backend state.
    // Cloning preserves their compact JSON bytes, so history needs no repeated
    // state serialization, normalization, or recurrence expansion.
    const entryBytes = boundedJson(metadata, LIMITS.historyBytes, false).bytes
      + Buffer.byteLength(',"before":') + current.stateBytes
      + Buffer.byteLength(',"after":') + after.bytes;
    const historyEntryBytes = [...current.historyEntryBytes, entryBytes];
    let historyBytes = 2; // Complete ordered array brackets, even when empty.
    for (let index = 0; index < historyEntryBytes.length; index += 1) {
      historyBytes += (index === 0 ? 0 : 1) + historyEntryBytes[index];
      requireModeled(historyBytes <= LIMITS.historyBytes);
    }
    return { state: after.state, stateBytes: after.bytes, revision, next_id: nextId,
      history: [...current.history, entry], historyEntryBytes };
  }

  const transport = boundary((request, context) => {
    requireModeled(ordinaryRecord(context, { required: ['binding', 'grants'], optional: ['signal'] }));
    checkBinding(context.binding);
    requireModeled(denseArray(context.grants, 64)
      && context.grants.every(grant => scalarString(grant, { max: 256 })));
    const grants = context.grants.slice();
    const signal = validateNativeSignal(context.signal);
    checkAbort(signal);
    requireModeled(ordinaryRecord(request, { required: ['operationId', 'method', 'target', 'headers', 'body'] }));
    const operation = operations.get(request.operationId);
    requireModeled(operation && request.method === operation.method);
    requireModeled(grants.includes('Calendars.ReadWrite') || (operation.read && grants.includes('Calendars.Read')));
    requireModeled(typeof request.target === 'string');
    let targetId = null;
    let instanceWindow;
    if (request.operationId === 'event.instances') {
      instanceWindow = instancesTarget(request.target);
      targetId = instanceWindow.eventId;
    } else if (operation.item) {
      requireModeled(request.target.startsWith(`${collection}/`));
      targetId = request.target.slice(collection.length + 1);
      requireModeled(idPattern.test(targetId));
    } else requireModeled(request.target === collection);

    const writeBody = operation.method === 'POST' || operation.method === 'PATCH';
    requireModeled(denseArray(request.headers, writeBody ? 2 : 1));
    const headerNames = new Set();
    for (const header of request.headers) {
      requireModeled(ordinaryRecord(header, { required: ['name', 'value'] })
        && typeof header.name === 'string' && header.value === 'application/json');
      const name = header.name.toLowerCase();
      requireModeled(!headerNames.has(name) && (name === 'accept' || (writeBody && name === 'content-type')));
      headerNames.add(name);
    }
    requireModeled(!writeBody || headerNames.has('content-type'));
    const bytes = copyNativeBytes(request.body, { maxBytes: LIMITS.requestBytes, allowNull: !writeBody });
    if (!writeBody) requireModeled(bytes.byteLength === 0);
    const resolved = operation.item ? resolveEvent(current.state, targetId, recurrenceContext) : undefined;
    if (operation.item) requireModeled(resolved !== undefined);
    const existing = resolved?.event;

    if (operation.read) {
      let payload = operation.item ? existing : { value: current.state.events };
      if (instanceWindow) {
        requireModeled(existing.type === 'seriesMaster' && resolved.master === undefined);
        const slots = indexExceptions(current.state.exceptions).get(existing.id);
        payload = { value: recurrenceContext.expandInstances(existing, instanceWindow, slots) };
      }
      const result = successResponse(200, payload);
      checkAbort(signal);
      return result;
    }

    // Managed events can only change through the shared meeting authority.
    requireModeled(!existing || !Object.hasOwn(existing, 'officeTownMeeting'));

    let events = current.state.events;
    let exceptions = current.state.exceptions;
    let nextId = current.next_id;
    let status = 200;
    if (request.operationId === 'event.delete') {
      if (resolved.master) {
        exceptions = replaceException(exceptions, {
          seriesMasterId: resolved.master.id, ordinal: resolved.ordinal, kind: 'cancelled',
        });
      } else {
        events = events.filter(event => event.id !== targetId);
        exceptions = exceptions.filter(entry => entry.seriesMasterId !== targetId);
      }
    } else {
      const input = parseStrictJson(bytes, { maxBytes: LIMITS.requestBytes, maxDepth: LIMITS.jsonDepth });
      if (resolved?.master) {
        // Validate this PATCH independently before merging: a stored time pair
        // never permits a one-sided replacement in a later request.
        const patch = overrideValue(input);
        const previous = exceptions.find(entry => entry.seriesMasterId === resolved.master.id
          && entry.ordinal === resolved.ordinal);
        const overrides = overrideValue({ ...previous?.overrides, ...patch });
        exceptions = replaceException(exceptions, {
          seriesMasterId: resolved.master.id, ordinal: resolved.ordinal, kind: 'override', overrides,
        });
      } else {
        if (request.operationId === 'event.create') requireModeled(events.length < LIMITS.events);
        const writable = writableValues(input, existing, recurrenceContext);
        if (request.operationId === 'event.create') {
          requireModeled(nextId <= LIMITS.lastId);
          targetId = writable.recurrence === null
            ? 'cc-e1-' + String(nextId).padStart(8, '0') : 'cr-nd1-s-' + nextId;
          nextId += 1;
          events = [...events, projection(targetId, writable)];
          status = 201;
        } else {
          const event = projection(targetId, writable);
          events = events.map(value => value.id === targetId ? event : value);
        }
      }
    }
    const candidate = prepareCommit({ ...current.state, binding: fixedBinding, events, exceptions },
      request.operationId, targetId, nextId);
    const result = request.operationId === 'event.delete'
      ? successResponse(204)
      : successResponse(status, resolveEvent(candidate.state, targetId, recurrenceContext).event);
    checkAbort(signal);
    current = candidate;
    return result;
  });

  function hostArguments(args, required = [], optional = []) {
    requireModeled(ordinaryRecord(args, { required: ['binding', ...required], optional }));
    checkBinding(args.binding);
  }

  function recognized(handle) {
    const saved = snapshots.records.get(handle);
    requireModeled(saved !== undefined && saved.issuer === issuer && saved.profile_id === profileId
      && saved.profile_version === profileVersion && saved.rulePin === rulePin
      && saved.rulePin.id === rulePin.id && saved.rulePin.sha256 === rulePin.sha256
      && saved.rulePin.bytes === rulePin.bytes);
    return saved;
  }

  const host = Object.freeze({
    projectMeeting: boundary(args => {
      hostArguments(args, ['effect', 'projection']);
      const { effect } = args;
      requireModeled(ordinaryRecord(effect, { required: ['effect_id', ...meetingScope] })
        && identity(effect.effect_id));
      const entry = meetingEntry({ event_id: meetingId(effect),
        ...Object.fromEntries(meetingScope.map(key => [key, effect[key]])), projection: args.projection }, fixedBinding);
      const previous = current.state.meeting_projections ?? [];
      const existing = previous.find(item => item.event_id === entry.event_id);
      // Old seeds allowed this prefix. Never claim or erase a preexisting
      // ordinary appointment merely because its ID matches the derived ID.
      requireModeled(existing || !current.state.events.some(event => event.id === entry.event_id));
      if (existing) monotonicMeeting(existing.projection, entry.projection);
      if (!existing || stable(existing) !== stable(entry)) {
        const meetings = [...previous.filter(item => item.event_id !== entry.event_id), entry];
        const events = current.state.events.filter(event => event.id !== entry.event_id);
        if (meetingPresent(entry)) events.push(meetingEvent(entry));
        const candidate = prepareCommit({ ...current.state, events, meeting_projections: meetings },
          'host.project_meeting', entry.event_id);
        current = candidate;
      }
      return { event_id: entry.event_id, meeting_id: entry.meeting_id, principal_id: entry.principal_id,
        meeting_version: entry.projection.version, present: meetingPresent(entry), revision: current.revision,
        projection_digest: digest(entry.projection) };
    }),
    exportActive() { return structuredClone({ ...current, history: [], historyEntryBytes: [] }); },
    exportHistory() { return structuredClone(current.history); },
    acceptHistory() { current = { ...current, history: [], historyEntryBytes: [] }; },
    restoreActive(saved) {
      requireModeled(current.revision === 0 && snapshots.records.size === 0
        && Number.isSafeInteger(saved.revision) && saved.revision >= 0
        && Number.isSafeInteger(saved.next_id) && saved.next_id >= 1
        && Array.isArray(saved.history) && saved.history.length === 0
        && Array.isArray(saved.historyEntryBytes) && saved.historyEntryBytes.length === 0);
      const checked = stateValue(saved.state, fixedBinding, recurrenceContext);
      current = { ...structuredClone(saved), state: checked.state, stateBytes: checked.bytes };
    },
    readback: boundary(args => {
      hostArguments(args);
      return view();
    }),
    snapshot: boundary(args => {
      hostArguments(args);
      // A fresh full-state normalization and complete response preflight run
      // before any new capability or cumulative charge can be published.
      const saved = stateValue(current.state, fixedBinding, recurrenceContext);
      const bytes = snapshots.bytes + saved.bytes;
      requireModeled(snapshots.records.size < LIMITS.snapshots && bytes <= LIMITS.snapshotBytes);
      const handle = Object.freeze(Object.create(null));
      const record = Object.freeze({ issuer, profile_id: profileId, profile_version: profileVersion,
        rulePin, state: saved.state });
      const records = new Map(snapshots.records);
      records.set(handle, record);
      snapshots = { records, bytes };
      return handle;
    }),
    readSnapshot: boundary(args => {
      hostArguments(args, ['snapshot']);
      return structuredClone(recognized(args.snapshot).state);
    }),
    restore: boundary(args => {
      hostArguments(args, ['snapshot', 'expected_revision'], ['signal']);
      const signal = validateNativeSignal(args.signal);
      checkAbort(signal);
      const saved = recognized(args.snapshot);
      requireModeled(Number.isSafeInteger(args.expected_revision) && args.expected_revision >= 0
        && args.expected_revision === current.revision);
      const candidate = prepareCommit(saved.state, 'host.restore', null);
      const result = view(candidate);
      checkAbort(signal);
      current = candidate;
      return result;
    }),
  });
  return Object.freeze({ transport, host });
});
