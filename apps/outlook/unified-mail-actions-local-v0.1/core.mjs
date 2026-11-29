import { AdapterHostError, EnvironmentIncompleteError } from '../adapter/core.mjs';
import { denseArray, fields, scalarString, signalAborted } from '../adapter-v0.2/data.mjs';
import { createUnifiedUploadBackend } from '../backend-unified-mail-actions-v0.1/core.mjs';
import { createOutlookContactsBackend } from '../contacts-patch-v0.1/core.mjs';
import { withContactQuery } from '../contacts-query-v0.2/query.mjs';
import { createOutlookSettingsBackend } from '../settings-v0.1/core.mjs';
import { validateBinding } from '../settings-v0.1/validation.mjs';
import { createOutlookAppointmentsBackend } from '../calendar-unified-v0.1/core.mjs';
import { createOutlookAdapter } from '../unified-mail-actions-v0.1/core.mjs';

import { createMeetingOwner } from '../unified-mail-actions-mcp-v0.1/meeting-owner.mjs';

const executionKeys = ['principal_id', 'task_id', 'attempt_id'];
const domainKeys = ['principal_id', 'tenant_id', 'mailbox_id'];
const calendarKeys = [...domainKeys, 'calendar_id'];
const requestKeys = ['operationId', 'method', 'target', 'headers', 'body'];
const contactOperations = new Set(['contact.list', 'contact.get', 'contact.create', 'contact.update', 'contact.delete']);
const settingsOperations = new Set(['mailbox_settings.get', 'mailbox_settings.update']);
const calendarOperations = new Set(['event.list', 'event.get', 'event.create', 'event.update', 'event.delete', 'event.instances']);

function modeled(condition) { if (!condition) throw new EnvironmentIncompleteError(); }
function grantsCopy(value, allowed) {
  modeled(denseArray(value, allowed.length) && value.every(grant => allowed.includes(grant))
    && new Set(value).size === value.length);
  return Object.freeze([...value]);
}

// Construct each selected owner exactly once. Never call an older local factory:
// that would allocate a hidden old mailbox beside the new aggregate authority.
export function createOutlookUnifiedLocal(configuration) {
  try {
    modeled(fields(configuration, ['binding', 'mail', 'contacts', 'settings', 'calendar', 'meetings'])
      && fields(configuration.binding, executionKeys)
      && executionKeys.every(key => scalarString(configuration.binding[key], 1, 256))
      && fields(configuration.mail, ['scopes', 'seed_json', 'upload_now'])
      && fields(configuration.contacts, ['seed', 'grants'])
      && fields(configuration.settings, ['seed', 'grants'])
      && fields(configuration.calendar, ['seed', 'grants'])
      && fields(configuration.contacts.seed, ['binding', 'default_contacts_folder_id', 'contacts'])
      && fields(configuration.settings.seed, ['contractVersion', 'binding', 'mailboxSettings'])
      && fields(configuration.calendar.seed, ['binding', 'events'])
      && fields(configuration.calendar.seed.binding, calendarKeys)
      && calendarKeys.every(key => scalarString(configuration.calendar.seed.binding[key], 1, 256)));
    const binding = Object.freeze({ ...configuration.binding });
    const domainBinding = Object.freeze(validateBinding(configuration.settings.seed.binding));
    const contactBinding = validateBinding(configuration.contacts.seed.binding);
    const calendarBinding = Object.freeze({ ...configuration.calendar.seed.binding });
    modeled(domainBinding.principal_id === binding.principal_id
      && domainKeys.every(key => contactBinding[key] === domainBinding[key] && calendarBinding[key] === domainBinding[key]));
    const scopes = grantsCopy(configuration.mail.scopes, ['Mail.Read', 'Mail.ReadWrite', 'Mail.ReadBasic', 'Mail.Send']);
    const contactGrants = grantsCopy(configuration.contacts.grants, ['Contacts.Read', 'Contacts.ReadWrite']);
    const settingsGrants = grantsCopy(configuration.settings.grants, ['MailboxSettings.Read', 'MailboxSettings.ReadWrite']);
    const calendarGrants = grantsCopy(configuration.calendar.grants, ['Calendars.Read', 'Calendars.ReadWrite']);
    const mail = createUnifiedUploadBackend({ binding, mailbox_binding: domainBinding, scopes,
      seed_json: configuration.mail.seed_json, upload_now: configuration.mail.upload_now });
    const contacts = createOutlookContactsBackend({ seed: configuration.contacts.seed });
    const settings = createOutlookSettingsBackend({ seed: configuration.settings.seed });
    const calendar = createOutlookAppointmentsBackend({ seed: configuration.calendar.seed });
    const queriedContacts = withContactQuery(contacts.transport);

    function route(operations, transport, selectedBinding, grants) {
      return function localTransport(request, context) {
        try {
          modeled(fields(context, ['binding'], ['signal']) && fields(context.binding, executionKeys)
            && executionKeys.every(key => context.binding[key] === binding[key])
            && !signalAborted(context.signal) && fields(request, requestKeys)
            && operations.has(request.operationId));
        } catch { throw new EnvironmentIncompleteError(); }
        return transport(request, { binding: selectedBinding, grants, signal: context.signal });
      };
    }
    const mailTransport = mail.transport; // Exact route identity, not a wrapper.
    const settingsTransport = route(settingsOperations, settings.transport, domainBinding, settingsGrants);
    const contactsTransport = route(contactOperations, queriedContacts, domainBinding, contactGrants);
    const calendarTransport = route(calendarOperations, calendar.transport, calendarBinding, calendarGrants);
    const base = { binding, mailbox_binding: domainBinding, calendar_binding: calendarBinding, scopes,
      uploadOwner: mail.uploadOwner, mailTransport, settingsTransport, contactsTransport, calendarTransport };
    const meetings = createMeetingOwner({ ...base, meetings: configuration.meetings });
    const adapter = createOutlookAdapter({ ...base, meetingTransport: meetings.meetingTransport });
    return Object.freeze({ binding, domainBinding, calendarBinding, scopes,
      uploadOwner: mail.uploadOwner, adapter, mailTransport, settingsTransport, contactsTransport, calendarTransport,
      meetingAdmission: meetings.meetingAdmission, meetingOwner: meetings.meetingOwner, meetingTransport: meetings.meetingTransport,
      host: Object.freeze({ mail: mail.host, contacts: contacts.host, settings: settings.host, calendar: calendar.host, meetings: meetings.host }) });
  } catch { throw new AdapterHostError('INVALID_CONFIGURATION'); }
}

