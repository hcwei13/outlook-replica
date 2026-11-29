import { AdapterHostError } from '../adapter/core.mjs';
import { fields } from '../adapter-v0.2/data.mjs';
import { prepareBaseConfiguration, prepareConfiguration } from '../unified-mail-actions-v0.1/bridge.mjs';
import { createMeetingOwner as createNativeMeetingOwner,
  prepareMeetingAdmission as prepareNativeMeetingAdmission } from '../unified-mcp-v0.5/meeting-owner.mjs';

const associations = new WeakMap(); // Identity association ONLY, never a consumed ledger.
const baseKeys = ['binding', 'mailbox_binding', 'calendar_binding', 'scopes', 'uploadOwner',
  'mailTransport', 'settingsTransport', 'contactsTransport', 'calendarTransport'];
const identityKeys = ['uploadOwner', 'mailTransport', 'settingsTransport', 'contactsTransport', 'calendarTransport'];
const bindings = Object.freeze({
  binding: ['principal_id', 'task_id', 'attempt_id'],
  mailbox_binding: ['principal_id', 'tenant_id', 'mailbox_id'],
  calendar_binding: ['principal_id', 'tenant_id', 'mailbox_id', 'calendar_id'],
});

function requireConfiguration(condition) {
  if (!condition) throw new AdapterHostError('INVALID_CONFIGURATION');
}

export function createMeetingOwner(input) {
  requireConfiguration(fields(input, [...baseKeys, 'meetings']));
  const base = prepareBaseConfiguration(Object.fromEntries(baseKeys.map(key => [key, input[key]])));
  const native = createNativeMeetingOwner({ binding: base.binding, domainBinding: base.mailbox_binding,
    calendarBinding: base.calendar_binding, meetings: input.meetings,
    mailTransport: base.mailTransport, contactsTransport: base.contactsTransport,
    calendarTransport: base.calendarTransport });
  const meetingAdmission = Object.freeze(Object.create(null));
  associations.set(meetingAdmission, Object.freeze({ base, nativeAdmission: native.meetingAdmission }));
  return Object.freeze({ meetingAdmission, meetingTransport: native.meetingTransport,
    meetingOwner: native.meetingOwner, host: native.host });
}

export function prepareMeetingAdmission(input) {
  const actual = prepareConfiguration(input, 'mcp');
  const record = associations.get(actual.meetingAdmission);
  requireConfiguration(record);
  const expected = record.base;
  requireConfiguration(identityKeys.every(key => actual[key] === expected[key])
    && Object.entries(bindings).every(([field, keys]) => keys.every(key => actual[field][key] === expected[field][key]))
    && actual.scopes.length === expected.scopes.length
    && actual.scopes.every((scope, index) => scope === expected.scopes[index]));
  // The original native implementation alone owns permanent consumption.
  return prepareNativeMeetingAdmission({ binding: expected.binding, mailTransport: expected.mailTransport,
    contactsTransport: expected.contactsTransport, calendarTransport: expected.calendarTransport,
    meetingAdmission: record.nativeAdmission });
}

