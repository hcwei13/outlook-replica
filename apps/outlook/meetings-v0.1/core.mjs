import { PROFILE, LIMITS } from './profile.mjs';
import { EnvironmentIncompleteError } from '../adapter-mi-v0.1/core.mjs';
import { ordinaryRecord, denseArray, scalarString, copyNativeBytes,
  validateNativeSignal, checkAbort } from '../cc-common-v0.1/data.mjs';
import { parseStrictJson } from '../cc-common-v0.1/json.mjs';
import { jsonBytes, jsonResponse, emptyResponse, preflightSuccess } from '../cc-common-v0.1/wire.mjs';

const brands = new WeakMap();
const ID = /^[A-Za-z0-9_-]{1,128}(?![\s\S])/;
const CONTROL = ['principal_id', 'tenant_id', 'task_id', 'attempt_id'];
const EXECUTION = ['principal_id', 'task_id', 'attempt_id'];
const MEMBER_BINDING = ['principal_id', 'tenant_id', 'mailbox_id', 'calendar_id'];
const CONTENT = ['subject', 'body', 'start', 'end', 'location'];
const MEETING = ['id', ...CONTENT, 'organizerId', 'status', 'meetingVersion', 'attendees'];
const COLLECTION = '/local/mi1/meetings';
const actions = ['list', 'get', 'invite', 'update', 'cancel', 'accept', 'tentative', 'decline'];
const replies = Object.freeze({ accept: 'accepted', tentative: 'tentativelyAccepted', decline: 'declined' });
const initialState = () => ({ domainEpoch: 1, meetings: [] });
const clone = value => JSON.parse(JSON.stringify(value));
const equal = (left, right) => JSON.stringify(left) === JSON.stringify(right);
const assert = condition => { if (!condition) throw new TypeError('Unmodeled state.'); };
const integer = (value, min, max = Number.MAX_SAFE_INTEGER) =>
  Number.isSafeInteger(value) && !Object.is(value, -0) && value >= min && value <= max;
const identifier = value => typeof value === 'string' && ID.test(value);
const ordered = (left, right) => left < right ? -1 : left > right ? 1 : 0;
const serialId = serial => 'mi1-m-' + String(serial).padStart(8, '0');
const hasRead = member => member.grants.includes('Calendars.Read') || member.grants.includes('Calendars.ReadWrite');
const hasWrite = member => member.grants.includes('Calendars.ReadWrite');

function freeze(value) {
  if (value && typeof value === 'object') {
    for (const child of Object.values(value)) freeze(child);
    Object.freeze(value);
  }
  return value;
}

function boundary(action) {
  try { return action(); } catch { throw new EnvironmentIncompleteError(); }
}

function bindingCopy(value, keys) {
  assert(ordinaryRecord(value, { required: keys }));
  assert(keys.every(key => scalarString(value[key], { min: 1, max: 256 })));
  return Object.fromEntries(keys.map(key => [key, value[key]]));
}

function configurationCopy(value) {
  assert(ordinaryRecord(value, { required: ['binding', 'roster'] }));
  const binding = bindingCopy(value.binding, CONTROL);
  assert(denseArray(value.roster, LIMITS.rosterMembers) && value.roster.length >= 2);
  const roster = value.roster.map(member => {
    assert(ordinaryRecord(member, { required: ['memberId', 'role', 'label', 'binding', 'grants'] }));
    assert(identifier(member.memberId) && ['organizer', 'attendee'].includes(member.role));
    assert(scalarString(member.label, { min: 1, max: 512 }));
    const memberBinding = bindingCopy(member.binding, MEMBER_BINDING);
    assert(memberBinding.tenant_id === binding.tenant_id);
    assert(denseArray(member.grants, 64) && member.grants.every(grant => scalarString(grant, { max: 256 })));
    return { memberId: member.memberId, role: member.role, label: member.label,
      binding: memberBinding, grants: member.grants.slice() };
  }).sort((left, right) => ordered(left.memberId, right.memberId));
  const organizers = roster.filter(member => member.role === 'organizer');
  assert(organizers.length === 1 && organizers[0].binding.principal_id === binding.principal_id);
  assert(new Set(roster.map(member => member.memberId)).size === roster.length);
  assert(new Set(roster.map(member => member.binding.principal_id)).size === roster.length);
  assert(new Set(roster.map(member => member.binding.mailbox_id)).size === roster.length);
  const result = { binding, roster };
  assert(jsonBytes(result).length <= LIMITS.configurationBytes);
  return freeze(result);
}

function validDate(value) {
  assert(ordinaryRecord(value, { required: ['dateTime', 'timeZone'] }) && value.timeZone === 'UTC');
  assert(typeof value.dateTime === 'string'
    && /^[0-9]{4}-[0-9]{2}-[0-9]{2}T[0-9]{2}:[0-9]{2}:[0-9]{2}\.0000000(?![\s\S])/.test(value.dateTime));
  const year = Number(value.dateTime.slice(0, 4));
  const month = Number(value.dateTime.slice(5, 7));
  const day = Number(value.dateTime.slice(8, 10));
  const leap = year % 4 === 0 && (year % 100 !== 0 || year % 400 === 0);
  const days = [31, leap ? 29 : 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];
  assert(year >= 1 && month >= 1 && month <= 12 && day >= 1 && day <= days[month - 1]);
  assert(Number(value.dateTime.slice(11, 13)) <= 23
    && Number(value.dateTime.slice(14, 16)) <= 59 && Number(value.dateTime.slice(17, 19)) <= 59);
  return { dateTime: value.dateTime, timeZone: 'UTC' };
}

function contentField(key, value) {
  if (key === 'subject') { assert(scalarString(value, { max: 512 })); return value; }
  if (key === 'body') {
    assert(ordinaryRecord(value, { required: ['contentType', 'content'] })
      && value.contentType === 'html' && scalarString(value.content, { max: 4096 }));
    return { contentType: 'html', content: value.content };
  }
  if (key === 'location') {
    assert(ordinaryRecord(value, { required: ['displayName'] }) && scalarString(value.displayName, { max: 256 }));
    return { displayName: value.displayName };
  }
  return validDate(value);
}

function businessBody(action, bytes) {
  const raw = parseStrictJson(bytes, { maxBytes: LIMITS.requestBytes, maxDepth: LIMITS.jsonDepth });
  if (action === 'invite') {
    assert(ordinaryRecord(raw, { required: ['domainEpoch', 'attendeeIds', 'subject', 'start', 'end'], optional: ['body', 'location'] }));
    assert(integer(raw.domainEpoch, 1));
    assert(denseArray(raw.attendeeIds, LIMITS.attendees) && raw.attendeeIds.length >= 1
      && raw.attendeeIds.every(identifier) && new Set(raw.attendeeIds).size === raw.attendeeIds.length);
    const subject = contentField('subject', raw.subject);
    const start = contentField('start', raw.start);
    const end = contentField('end', raw.end);
    assert(start.dateTime < end.dateTime);
    const body = Object.hasOwn(raw, 'body') ? contentField('body', raw.body) : { contentType: 'html', content: '' };
    const location = Object.hasOwn(raw, 'location') ? contentField('location', raw.location) : { displayName: '' };
    return { domainEpoch: raw.domainEpoch, attendeeIds: raw.attendeeIds.slice().sort(ordered), subject, start, end, body, location };
  }
  const required = ['domainEpoch', 'meetingVersion'];
  if (action === 'update') required.push('patch');
  if (Object.hasOwn(replies, action)) required.push('replySequence');
  assert(ordinaryRecord(raw, { required }));
  assert(integer(raw.domainEpoch, 1) && integer(raw.meetingVersion, 1, LIMITS.cancelledVersion));
  if (Object.hasOwn(replies, action)) assert(integer(raw.replySequence, 1, LIMITS.replySequence));
  if (action === 'update') {
    assert(ordinaryRecord(raw.patch, { optional: CONTENT }) && Object.keys(raw.patch).length > 0);
    const patch = {};
    for (const key of CONTENT) if (Object.hasOwn(raw.patch, key)) patch[key] = contentField(key, raw.patch[key]);
    // The merged pair belongs to candidate validation, after all identity/fences.
    return { domainEpoch: raw.domainEpoch, meetingVersion: raw.meetingVersion, patch };
  }
  return raw;
}

export function createOutlookMeetingsBackend(configuration) {
  return boundary(() => {
    const config = configurationCopy(configuration);
    const members = new Map(config.roster.map(member => [member.memberId, member]));
    const organizer = config.roster.find(member => member.role === 'organizer');
    let current = freeze({ state: initialState(), revision: 0, next_id: 1, history: [] });
    let savedStore = { records: new Map(), bytes: 0 };
    let claimed = new Set();

    function matchesBinding(value, expected, keys) {
      const copied = bindingCopy(value, keys);
      assert(keys.every(key => copied[key] === expected[key]));
    }

    function validateState(state, allocated) {
      assert(ordinaryRecord(state, { required: ['domainEpoch', 'meetings'] }) && integer(state.domainEpoch, 1));
      assert(denseArray(state.meetings, LIMITS.meetings));
      let previousId = '';
      for (const meeting of state.meetings) {
        assert(ordinaryRecord(meeting, { required: MEETING }));
        assert(identifier(meeting.id) && meeting.id > previousId && allocated.has(meeting.id));
        previousId = meeting.id;
        const canonical = { id: meeting.id };
        for (const key of CONTENT) canonical[key] = contentField(key, meeting[key]);
        assert(meeting.start.dateTime < meeting.end.dateTime && meeting.organizerId === organizer.memberId);
        assert(meeting.status === 'active' || meeting.status === 'cancelled');
        assert(integer(meeting.meetingVersion, meeting.status === 'active' ? 1 : 2,
          meeting.status === 'active' ? LIMITS.activeVersion : LIMITS.cancelledVersion));
        assert(denseArray(meeting.attendees, LIMITS.attendees) && meeting.attendees.length >= 1);
        let previousMember = '';
        const attendees = meeting.attendees.map(attendee => {
          assert(ordinaryRecord(attendee, { required: ['memberId', 'reply', 'replySequence'] }));
          assert(identifier(attendee.memberId) && attendee.memberId > previousMember
            && members.get(attendee.memberId)?.role === 'attendee');
          previousMember = attendee.memberId;
          assert(['notResponded', ...Object.values(replies)].includes(attendee.reply));
          assert(integer(attendee.replySequence, 0, LIMITS.replySequence));
          assert((attendee.reply === 'notResponded') === (attendee.replySequence === 0));
          return { memberId: attendee.memberId, reply: attendee.reply, replySequence: attendee.replySequence };
        });
        Object.assign(canonical, { organizerId: organizer.memberId, status: meeting.status,
          meetingVersion: meeting.meetingVersion, attendees });
        assert(equal(canonical, meeting));
      }
      assert(equal(state, { domainEpoch: state.domainEpoch, meetings: state.meetings }));
      assert(jsonBytes(state).length <= LIMITS.stateBytes);
    }

    function sameOthers(before, after, id) {
      assert(equal(before.meetings.filter(meeting => meeting.id !== id),
        after.meetings.filter(meeting => meeting.id !== id)));
    }

    function transition(entry, allocated, nextSerial) {
      const { before, after, operationId, targetId, actorMemberId } = entry;
      if (operationId === 'host.restore') {
        assert(targetId === null && actorMemberId === null && before.domainEpoch < Number.MAX_SAFE_INTEGER
          && after.domainEpoch === before.domainEpoch + 1);
        assert([...savedStore.records.values()].some(saved => saved.record.sourceEpoch <= before.domainEpoch
          && equal(saved.record.business.meetings, after.meetings)));
        return nextSerial;
      }
      assert(typeof operationId === 'string' && operationId.startsWith('meeting.'));
      const action = operationId.slice('meeting.'.length);
      assert(actions.includes(action) && action !== 'list' && action !== 'get');
      assert(identifier(targetId) && identifier(actorMemberId));
      const actor = members.get(actorMemberId);
      assert(actor && hasWrite(actor) && before.domainEpoch === after.domainEpoch);
      const previous = before.meetings.find(meeting => meeting.id === targetId);
      const next = after.meetings.find(meeting => meeting.id === targetId);
      assert(next);
      sameOthers(before, after, targetId);
      if (action === 'invite') {
        assert(actor.role === 'organizer' && !previous && targetId === serialId(nextSerial)
          && nextSerial <= LIMITS.lastId && after.meetings.length === before.meetings.length + 1);
        assert(next.status === 'active' && next.meetingVersion === 1
          && next.attendees.every(attendee => attendee.reply === 'notResponded' && attendee.replySequence === 0));
        allocated.add(targetId);
        return nextSerial + 1;
      }
      assert(previous && previous.status === 'active' && after.meetings.length === before.meetings.length);
      if (action === 'update') {
        assert(actor.role === 'organizer' && previous.meetingVersion < LIMITS.activeVersion);
        const expected = clone(previous);
        for (const key of CONTENT) expected[key] = clone(next[key]);
        expected.meetingVersion += 1;
        expected.attendees = previous.attendees.map(({ memberId }) => ({ memberId, reply: 'notResponded', replySequence: 0 }));
        assert(equal(expected, next));
      } else if (action === 'cancel') {
        assert(actor.role === 'organizer' && previous.meetingVersion <= LIMITS.activeVersion);
        assert(equal({ ...previous, status: 'cancelled', meetingVersion: previous.meetingVersion + 1 }, next));
      } else {
        assert(actor.role === 'attendee');
        const self = previous.attendees.find(attendee => attendee.memberId === actor.memberId);
        assert(self && self.replySequence < LIMITS.replySequence);
        const expected = { ...previous, attendees: previous.attendees.map(attendee => attendee.memberId === actor.memberId
          ? { memberId: actor.memberId, reply: replies[action], replySequence: self.replySequence + 1 } : attendee) };
        assert(equal(expected, next));
      }
      return nextSerial;
    }

    function validateLive(live) {
      assert(equal(configurationCopy(config), config));
      assert(ordinaryRecord(live, { required: ['state', 'revision', 'next_id', 'history'] })
        && integer(live.revision, 0) && integer(live.next_id, 1));
      assert(denseArray(live.history, LIMITS.history) && live.revision === live.history.length);
      // Derive the allocation namespace from complete entries, never from an ID suffix.
      const allAllocated = new Set();
      let allocatedCount = 0;
      for (const entry of live.history) {
        assert(ordinaryRecord(entry, { required: ['revision', 'operationId', 'targetId', 'actorMemberId', 'before', 'after'] }));
        if (entry.operationId === 'meeting.invite') {
          allocatedCount += 1; allAllocated.add(serialId(allocatedCount));
        }
      }
      validateState(live.state, allAllocated);
      const allocated = new Set();
      let nextSerial = 1;
      let previous = initialState();
      for (let index = 0; index < live.history.length; index += 1) {
        const entry = live.history[index];
        assert(integer(entry.revision, 1) && entry.revision === index + 1);
        validateState(entry.before, allocated);
        assert(equal(entry.before, previous));
        const afterAllocated = entry.operationId === 'meeting.invite'
          ? new Set([...allocated, serialId(nextSerial)]) : allocated;
        validateState(entry.after, afterAllocated);
        nextSerial = transition(entry, allocated, nextSerial);
        previous = entry.after;
      }
      assert(equal(previous, live.state) && live.next_id === nextSerial && nextSerial === allocatedCount + 1);
      assert(jsonBytes(live.history).length <= LIMITS.historyBytes);
      return allocated;
    }

    function validateSaved(record, live, allocated) {
      assert(ordinaryRecord(record, { required: ['profileId', 'profileVersion', 'binding', 'roster', 'sourceEpoch', 'business'] }));
      assert(record.profileId === PROFILE.id && record.profileVersion === PROFILE.version);
      const savedConfiguration = { binding: record.binding, roster: record.roster };
      assert(equal(configurationCopy(savedConfiguration), savedConfiguration) && equal(savedConfiguration, config));
      assert(integer(record.sourceEpoch, 1) && record.sourceEpoch <= live.state.domainEpoch);
      assert(ordinaryRecord(record.business, { required: ['meetings'] }));
      const source = { domainEpoch: record.sourceEpoch, meetings: record.business.meetings };
      validateState(source, allocated);
      assert(equal(source, initialState()) || live.history.some(entry => equal(source, entry.before) || equal(source, entry.after)));
      const bytes = jsonBytes(record).length;
      assert(bytes <= LIMITS.snapshotBytes);
      return bytes;
    }

    function validateSnapshots(live, allocated) {
      assert(savedStore.records.size <= LIMITS.snapshots);
      let total = 0;
      for (const saved of savedStore.records.values()) {
        const bytes = validateSaved(saved.record, live, allocated);
        assert(bytes === saved.bytes); total += bytes;
      }
      assert(integer(savedStore.bytes, 0) && total === savedStore.bytes && total <= LIMITS.snapshotBytes);
    }

    function visible(meeting, member) {
      return member.role === 'organizer' || meeting.attendees.some(attendee => attendee.memberId === member.memberId);
    }

    function attendeeView(attendee) {
      return { memberId: attendee.memberId, label: members.get(attendee.memberId).label,
        reply: attendee.reply, replySequence: attendee.replySequence };
    }

    function item(state, meeting, member) {
      const value = { id: meeting.id, subject: meeting.subject, body: clone(meeting.body),
        start: clone(meeting.start), end: clone(meeting.end), location: clone(meeting.location),
        organizer: { memberId: organizer.memberId, label: organizer.label }, status: meeting.status };
      if (member.role === 'organizer') value.attendees = meeting.attendees.map(attendeeView);
      else value.self = attendeeView(meeting.attendees.find(attendee => attendee.memberId === member.memberId));
      return { local: { policy: PROFILE.policy, domainEpoch: state.domainEpoch,
        meetingVersion: meeting.meetingVersion, viewerRole: member.role }, meeting: value };
    }

    function list(state, member) {
      return { local: { policy: PROFILE.policy, domainEpoch: state.domainEpoch },
        value: state.meetings.filter(meeting => visible(meeting, member)).map(meeting => item(state, meeting, member)) };
    }

    function preflightViews(state) {
      for (const member of config.roster) {
        if (!hasRead(member)) continue;
        for (const meeting of state.meetings) {
          if (visible(meeting, member)) preflightSuccess(jsonResponse(200, item(state, meeting, member)));
        }
        preflightSuccess(jsonResponse(200, list(state, member)));
      }
    }

    function readbackFor(live) {
      const result = { profileId: PROFILE.id, profileVersion: PROFILE.version, configuration: config,
        state: live.state, revision: live.revision, next_id: live.next_id, history: live.history };
      assert(jsonBytes(result).length <= LIMITS.hostReadbackBytes);
      return clone(result);
    }

    function prepare(live, response) {
      validateLive(live);
      preflightViews(live.state);
      if (response !== undefined) preflightSuccess(response);
      const readback = readbackFor(live);
      return { live: freeze(live), readback };
    }

    function appended(state, operationId, targetId, actorMemberId, nextId = current.next_id) {
      return { state, revision: current.revision + 1, next_id: nextId,
        history: [...current.history, { revision: current.revision + 1, operationId, targetId,
          actorMemberId, before: clone(current.state), after: clone(state) }] };
    }

    function newWriteCapacity() {
      assert(current.revision < Number.MAX_SAFE_INTEGER);
      assert(current.history.length < LIMITS.history);
    }

    function requestParts(request, member) {
      assert(ordinaryRecord(request, { required: ['operationId', 'method', 'target', 'headers', 'body'] }));
      assert(typeof request.operationId === 'string' && request.operationId.startsWith('meeting.'));
      const action = request.operationId.slice('meeting.'.length);
      assert(actions.includes(action));
      const read = action === 'list' || action === 'get';
      assert(request.method === (read ? 'GET' : action === 'update' ? 'PATCH' : 'POST'));
      assert(read ? hasRead(member) : hasWrite(member));
      const hasId = action !== 'list' && action !== 'invite';
      let id = null;
      assert(typeof request.target === 'string');
      if (hasId) {
        const suffix = Object.hasOwn(replies, action) || action === 'cancel' ? '/' + action : '';
        assert(request.target.startsWith(COLLECTION + '/') && (suffix === '' || request.target.endsWith(suffix)));
        id = request.target.slice(COLLECTION.length + 1, suffix === '' ? undefined : -suffix.length);
        assert(identifier(id) && request.target === COLLECTION + '/' + id + suffix);
      } else assert(request.target === COLLECTION);
      assert(denseArray(request.headers));
      if (read) assert(request.headers.length === 0 && request.body === null);
      else {
        assert(request.headers.length === 1
          && ordinaryRecord(request.headers[0], { required: ['name', 'value'] })
          && request.headers[0].name === 'Content-Type' && request.headers[0].value === 'application/json');
      }
      const body = read ? null : businessBody(action, copyNativeBytes(request.body, { maxBytes: LIMITS.requestBytes }));
      return { action, id, read, body };
    }

    function execute(member, execution, request, context) {
      assert(ordinaryRecord(context, { required: ['binding'], optional: ['signal'] }));
      matchesBinding(context.binding, execution, EXECUTION);
      const signal = validateNativeSignal(context.signal);
      checkAbort(signal);
      const { action, id, read, body } = requestParts(request, member);
      const target = id === null ? null : current.state.meetings.find(meeting => meeting.id === id);
      if (id !== null) assert(target && visible(target, member));
      if (!read) {
        if (action === 'invite') {
          assert(body.attendeeIds.every(memberId => members.get(memberId)?.role === 'attendee'));
          assert(member.role === 'organizer');
        } else assert(member.role === (Object.hasOwn(replies, action) ? 'attendee' : 'organizer'));
        if (target) assert(target.status === 'active');
        assert(body.domainEpoch === current.state.domainEpoch);
        if (target) assert(body.meetingVersion === target.meetingVersion);
      }
      if (read) {
        const response = preflightSuccess(jsonResponse(200,
          action === 'list' ? list(current.state, member) : item(current.state, target, member)));
        checkAbort(signal); return response;
      }
      let self;
      if (Object.hasOwn(replies, action)) {
        self = target.attendees.find(attendee => attendee.memberId === member.memberId);
        assert(self);
        if (body.replySequence === self.replySequence && replies[action] === self.reply) {
          const response = preflightSuccess(emptyResponse(202));
          checkAbort(signal); return response;
        }
        assert(body.replySequence === self.replySequence + 1 && body.replySequence <= LIMITS.replySequence);
      }
      newWriteCapacity();
      if (action === 'invite') assert(integer(current.next_id, 1, LIMITS.lastId));
      if (action === 'update') assert(target.meetingVersion < LIMITS.activeVersion);
      if (action === 'cancel') assert(target.meetingVersion <= LIMITS.activeVersion);
      assert(current.state.meetings.length + (action === 'invite' ? 1 : 0) <= LIMITS.meetings);
      let changed;
      let nextId = current.next_id;
      if (action === 'invite') {
        changed = { id: serialId(nextId), subject: body.subject, body: body.body,
          start: body.start, end: body.end, location: body.location, organizerId: organizer.memberId,
          status: 'active', meetingVersion: 1, attendees: body.attendeeIds.map(memberId => ({ memberId, reply: 'notResponded', replySequence: 0 })) };
        nextId += 1;
      } else {
        changed = clone(target);
        if (action === 'update') {
          for (const key of CONTENT) if (Object.hasOwn(body.patch, key)) changed[key] = body.patch[key];
          changed.meetingVersion += 1;
          changed.attendees = target.attendees.map(({ memberId }) => ({ memberId, reply: 'notResponded', replySequence: 0 }));
        } else if (action === 'cancel') {
          changed.status = 'cancelled'; changed.meetingVersion += 1;
        } else changed.attendees = target.attendees.map(attendee => attendee.memberId === member.memberId
          ? { memberId: member.memberId, reply: replies[action], replySequence: body.replySequence } : clone(attendee));
      }
      const meetings = action === 'invite' ? [...current.state.meetings, changed]
        : current.state.meetings.map(meeting => meeting.id === id ? changed : meeting);
      meetings.sort((left, right) => ordered(left.id, right.id));
      const state = { domainEpoch: current.state.domainEpoch, meetings };
      const response = action === 'invite' || action === 'update'
        ? jsonResponse(action === 'invite' ? 201 : 200, item(state, changed, member)) : emptyResponse(202);
      const prepared = prepare(appended(state, 'meeting.' + action, changed.id, member.memberId, nextId), response);
      checkAbort(signal);
      current = prepared.live;
      return response;
    }

    const transports = new Map(config.roster.map(member => {
      const execution = freeze({ principal_id: member.binding.principal_id,
        task_id: config.binding.task_id, attempt_id: config.binding.attempt_id });
      const transport = Object.freeze((request, context) => boundary(() => execute(member, execution, request, context)));
      return [member.memberId, { execution, transport }];
    }));

    function issue(args) {
      assert(ordinaryRecord(args, { required: ['binding', 'memberId'] }));
      matchesBinding(args.binding, config.binding, CONTROL);
      assert(identifier(args.memberId) && members.has(args.memberId));
      const selected = transports.get(args.memberId);
      return Object.freeze({ binding: freeze(clone(selected.execution)), transport: selected.transport });
    }

    function hostArgs(args, extra = []) {
      assert(ordinaryRecord(args, { required: ['binding', ...extra], optional: ['signal'] }));
      matchesBinding(args.binding, config.binding, CONTROL);
      const signal = validateNativeSignal(args.signal);
      checkAbort(signal); return signal;
    }

    const host = Object.freeze({
      readback(args) {
        return boundary(() => {
          const signal = hostArgs(args);
          const allocated = validateLive(current);
          validateSnapshots(current, allocated);
          preflightViews(current.state);
          const result = readbackFor(current);
          checkAbort(signal); return result;
        });
      },
      snapshot(args) {
        return boundary(() => {
          const signal = hostArgs(args);
          const allocated = validateLive(current);
          validateSnapshots(current, allocated);
          preflightViews(current.state); readbackFor(current);
          const record = freeze({ profileId: PROFILE.id, profileVersion: PROFILE.version,
            binding: clone(config.binding), roster: clone(config.roster), sourceEpoch: current.state.domainEpoch,
            business: { meetings: clone(current.state.meetings) } });
          const bytes = validateSaved(record, current, allocated);
          assert(savedStore.records.size < LIMITS.snapshots && savedStore.bytes + bytes <= LIMITS.snapshotBytes);
          const records = new Map(savedStore.records);
          checkAbort(signal);
          const handle = Object.freeze(Object.create(null));
          records.set(handle, { record, bytes });
          savedStore = { records, bytes: savedStore.bytes + bytes };
          return handle;
        });
      },
      readSnapshot(args) {
        return boundary(() => {
          const signal = hostArgs(args, ['snapshot']);
          assert(savedStore.records.has(args.snapshot));
          const allocated = validateLive(current);
          const saved = savedStore.records.get(args.snapshot);
          validateSaved(saved.record, current, allocated);
          validateSnapshots(current, allocated);
          const result = clone(saved.record);
          checkAbort(signal); return result;
        });
      },
      restore(args) {
        return boundary(() => {
          const signal = hostArgs(args, ['snapshot', 'expected_revision']);
          assert(savedStore.records.has(args.snapshot));
          assert(integer(args.expected_revision, 0) && args.expected_revision === current.revision);
          const allocated = validateLive(current);
          const saved = savedStore.records.get(args.snapshot);
          validateSaved(saved.record, current, allocated);
          validateSnapshots(current, allocated);
          assert(current.state.domainEpoch < Number.MAX_SAFE_INTEGER);
          newWriteCapacity();
          const state = { domainEpoch: current.state.domainEpoch + 1, meetings: clone(saved.record.business.meetings) };
          const prepared = prepare(appended(state, 'host.restore', null, null));
          checkAbort(signal);
          current = prepared.live;
          return prepared.readback;
        });
      },
    });

    prepare(current);
    const backend = Object.freeze({ participant: args => boundary(() => issue(args)), host });
    brands.set(backend, args => {
      const slice = issue(args);
      assert(!claimed.has(args.memberId) && claimed.size < LIMITS.rosterMembers);
      const nextClaims = new Set(claimed); nextClaims.add(args.memberId);
      claimed = nextClaims;
      return slice;
    });
    return backend;
  });
}

export function claimOutlookMiSession(backend, args) {
  return boundary(() => {
    const claim = brands.get(backend);
    assert(claim); return claim(args);
  });
}
