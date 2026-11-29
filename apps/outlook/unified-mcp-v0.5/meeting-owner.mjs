import { types } from 'node:util';
import { AdapterHostError } from '../adapter/core.mjs';
import { denseArray, fields, scalarString } from '../adapter-v0.2/data.mjs';
import { createOutlookMiAdapter } from '../adapter-mi-v0.1/core.mjs';
import { createOutlookMeetingsBackend, claimOutlookMiSession } from '../meetings-v0.1/core.mjs';
import { createOutlookMiMcpSession } from '../mcp-mi-v0.1/core.mjs';

const admissions = new WeakMap(); // Association only; NEVER a consumed-claim ledger.
const executionKeys = ['principal_id', 'task_id', 'attempt_id'];
const domainKeys = ['principal_id', 'tenant_id', 'mailbox_id'];
const calendarKeys = [...domainKeys, 'calendar_id'];
const controlKeys = ['principal_id', 'tenant_id', 'task_id', 'attempt_id'];
const routeKeys = ['mailTransport', 'contactsTransport', 'calendarTransport'];

function requireConfiguration(condition) {
  if (!condition) throw new AdapterHostError('INVALID_CONFIGURATION');
}

function copyBinding(value, keys) {
  requireConfiguration(fields(value, keys) && keys.every(key => scalarString(value[key], 1, 256)));
  return Object.freeze(Object.fromEntries(keys.map(key => [key, value[key]])));
}

function equalBinding(actual, expected, keys) {
  requireConfiguration(keys.every(key => actual[key] === expected[key]));
}

// Copy only closed ordinary data. The original constructor remains authority
// for native identifiers, grants, uniqueness, roles, sizes and state semantics.
function copyMeetings(value) {
  requireConfiguration(fields(value, ['binding', 'roster']) && denseArray(value.roster, 5));
  const binding = copyBinding(value.binding, controlKeys);
  const roster = value.roster.map(member => {
    requireConfiguration(fields(member, ['memberId', 'role', 'label', 'binding', 'grants'])
      && scalarString(member.memberId, 1, 128) && scalarString(member.role, 1, 16)
      && scalarString(member.label, 1, 512) && denseArray(member.grants, 64)
      && member.grants.every(grant => scalarString(grant, 0, 256)));
    return Object.freeze({ memberId: member.memberId, role: member.role, label: member.label,
      binding: copyBinding(member.binding, calendarKeys), grants: Object.freeze(member.grants.slice()) });
  });
  return Object.freeze({ binding, roster: Object.freeze(roster) });
}

// Internal Host factory; no supplied backend or participant method is accepted.
export function createMeetingOwner(configuration) {
  try {
    requireConfiguration(fields(configuration, ['binding', 'domainBinding', 'calendarBinding', 'meetings', ...routeKeys])
      && routeKeys.every(key => typeof configuration[key] === 'function' && !types.isProxy(configuration[key])));
    const binding = copyBinding(configuration.binding, executionKeys);
    const domainBinding = copyBinding(configuration.domainBinding, domainKeys);
    const calendarBinding = copyBinding(configuration.calendarBinding, calendarKeys);
    const meetings = copyMeetings(configuration.meetings);
    const backend = createOutlookMeetingsBackend(meetings);
    const organizer = meetings.roster.find(member => member.role === 'organizer');
    equalBinding(meetings.binding, binding, executionKeys);
    requireConfiguration(meetings.binding.tenant_id === domainBinding.tenant_id);
    equalBinding(organizer.binding, domainBinding, domainKeys);
    equalBinding(organizer.binding, calendarBinding, calendarKeys);
    const slice = backend.participant({ binding: meetings.binding, memberId: organizer.memberId });
    const meetingAdmission = Object.freeze(Object.create(null));
    const record = Object.freeze({ backend, control: meetings.binding, organizer, binding,
      domainBinding, calendarBinding, slice,
      mailTransport: configuration.mailTransport, contactsTransport: configuration.contactsTransport,
      calendarTransport: configuration.calendarTransport });

    function select(args, attendeeOnly) {
      requireConfiguration(fields(args, ['binding', 'memberId']));
      equalBinding(copyBinding(args.binding, controlKeys), meetings.binding, controlKeys);
      requireConfiguration(typeof args.memberId === 'string');
      const member = meetings.roster.find(candidate => candidate.memberId === args.memberId);
      requireConfiguration(member && (!attendeeOnly || member.role === 'attendee'));
      return member.memberId;
    }

    const meetingOwner = Object.freeze({
      attendeeAdapter(args) {
        const memberId = select(args, true);
        const participant = backend.participant({ binding: meetings.binding, memberId });
        return Object.freeze({ memberId, binding: participant.binding, adapter: createOutlookMiAdapter(participant) });
      },
      attendeeSession(args) {
        const memberId = select(args, true);
        return createOutlookMiMcpSession({ backend, binding: meetings.binding, memberId });
      },
      nativeSession(args) {
        const memberId = select(args, false);
        return createOutlookMiMcpSession({ backend, binding: meetings.binding, memberId });
      },
    });
    admissions.set(meetingAdmission, record);
    return Object.freeze({ meetingAdmission, meetingTransport: slice.transport,
      meetingOwner, host: backend.host });
  } catch { throw new AdapterHostError('INVALID_CONFIGURATION'); }
}

// No property of the opaque capability is read. In particular a forged
// .participant/getter/Proxy never executes. No claim is made during preflight.
export function prepareMeetingAdmission(configuration) {
  try {
    requireConfiguration(fields(configuration, ['binding', ...routeKeys, 'meetingAdmission']));
    const binding = copyBinding(configuration.binding, executionKeys);
    const record = admissions.get(configuration.meetingAdmission);
    requireConfiguration(record);
    equalBinding(binding, record.binding, executionKeys);
    requireConfiguration(routeKeys.every(key => configuration[key] === record[key]));
    equalBinding(record.control, record.binding, executionKeys);
    requireConfiguration(record.control.tenant_id === record.domainBinding.tenant_id);
    equalBinding(record.organizer.binding, record.domainBinding, domainKeys);
    equalBinding(record.organizer.binding, record.calendarBinding, calendarKeys);
    requireConfiguration(record.organizer.role === 'organizer');
    return Object.freeze({
      meetingTransport: record.slice.transport,
      admit() {
        try {
          claimOutlookMiSession(record.backend, { binding: record.control, memberId: record.organizer.memberId });
        } catch { throw new AdapterHostError('INVALID_CONFIGURATION'); }
      },
    });
  } catch { throw new AdapterHostError('INVALID_CONFIGURATION'); }
}
