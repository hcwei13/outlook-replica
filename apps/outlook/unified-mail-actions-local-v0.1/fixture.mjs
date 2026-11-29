import { createSyntheticSettingsSeed } from '../settings-v0.1/seed.mjs';
import { createOutlookUnifiedLocal } from './core.mjs';

// Complete MA-C1.2 data, freshly allocated, not a legacy-seed conversion.
// Grants are explicit fixture choices, never defaults of the composition core.
export function createSyntheticUnifiedConfiguration() {
  const binding = { principal_id: 'ul-principal', task_id: 'ul-task', attempt_id: 'ul-attempt' };
  const domainBinding = { principal_id: binding.principal_id, tenant_id: 'ul-tenant', mailbox_id: 'ul-mailbox' };
  const settings = createSyntheticSettingsSeed();
  settings.binding = { ...domainBinding };
  settings.mailboxSettings.archiveFolder = 'ul-archive';
  function contact(id, displayName, address) {
    return {
      id, parentFolderId: 'ul-contacts', displayName, givenName: displayName.split(' ')[0],
      surname: '', companyName: 'Synthetic local', department: '', jobTitle: '',
      mobilePhone: '', personalNotes: '', emailAddresses: [{ name: displayName, address }],
    };
  }
  const control = { ...binding, tenant_id: domainBinding.tenant_id };
  function attendee(memberId, grants) {
    return { memberId, role: 'attendee', label: memberId,
      binding: { principal_id: 'cc-' + memberId, tenant_id: domainBinding.tenant_id,
        mailbox_id: 'cc-' + memberId + '-mailbox', calendar_id: 'cc-' + memberId + '-calendar' }, grants };
  }
  return {
    binding,
    mail: {
      scopes: ['Mail.ReadWrite', 'Mail.Send'],
      upload_now: 1893456000000, // 2030-01-01T00:00:00.000Z; no ambient clock.
      seed_json: JSON.stringify({
        schema_version: 'MA-C1.2', clock: '2030-01-01T00:00:00.000Z',
        mail_root_folder_id: 'ul-root', inbox_folder_id: 'ul-inbox',
        drafts_folder_id: 'ul-drafts', sent_items_folder_id: 'ul-sent',
        deleted_items_folder_id: 'ul-deleted', recoverable_items_deletions_folder_id: 'ul-recoverable',
        mailbox_from: { emailAddress: { address: 'mailbox@example.invalid' } },
        folders: [
          { id: 'ul-root', displayName: 'Mailbox', parentFolderId: null, isHidden: false },
          { id: 'ul-inbox', displayName: 'Inbox', parentFolderId: 'ul-root', isHidden: false },
          { id: 'ul-drafts', displayName: 'Drafts', parentFolderId: 'ul-root', isHidden: false },
          { id: 'ul-sent', displayName: 'Sent', parentFolderId: 'ul-root', isHidden: false },
          { id: 'ul-deleted', displayName: 'Deleted', parentFolderId: 'ul-root', isHidden: false },
          { id: 'ul-recoverable', displayName: 'Recoverable', parentFolderId: 'ul-root', isHidden: true },
          { id: 'ul-archive', displayName: 'Archive', parentFolderId: 'ul-root', isHidden: false },
        ],
        messages: [], attachments: [], submissions: [],
        mime_identity_namespace: '000102030405060708090a0b0c0d0e0f', mime_metadata: [],
      }),
    },
    contacts: {
      seed: {
        binding: { ...domainBinding }, default_contacts_folder_id: 'ul-contacts',
        contacts: [
          { ...contact('seed-ul-alice-a', 'Alice Local', 'alice.primary@example.invalid'),
            emailAddresses: [{ name: 'primary', address: 'alice.primary@example.invalid' },
              { name: 'selected', address: 'alice.selected@example.invalid' }] },
          contact('seed-ul-alice-b', 'Alice Local', 'alice.alternate@example.invalid'),
          contact('seed-ul-bob', 'Bob Local', 'bob@example.invalid'),
        ],
      },
      grants: ['Contacts.ReadWrite'],
    },
    settings: { seed: settings, grants: ['MailboxSettings.ReadWrite'] },
    calendar: { seed: { binding: { ...domainBinding, calendar_id: 'ul-calendar' }, events: [] },
      grants: ['Calendars.ReadWrite'] },
    meetings: { binding: control, roster: [
      { memberId: 'organizer', role: 'organizer', label: 'Convergence organizer',
        binding: { ...domainBinding, calendar_id: 'ul-calendar' }, grants: ['Calendars.ReadWrite'] },
      attendee('attendee-a', ['Calendars.ReadWrite']), attendee('attendee-b', ['Calendars.ReadWrite']),
      attendee('observer', ['Calendars.Read']), attendee('blocked', []),
    ] },
  };
}

export function createUnifiedLocalFixture() {
  return createOutlookUnifiedLocal(createSyntheticUnifiedConfiguration());
}

export function mcpConfiguration(local) {
  const { binding, domainBinding: mailbox_binding, calendarBinding: calendar_binding, scopes, uploadOwner, meetingAdmission,
    mailTransport, settingsTransport, contactsTransport, calendarTransport } = local;
  return { binding, mailbox_binding, calendar_binding, scopes, uploadOwner, meetingAdmission,
    mailTransport, settingsTransport, contactsTransport, calendarTransport };
}


export function directConfiguration(local) {
  const { meetingAdmission, ...base } = mcpConfiguration(local);
  return { ...base, meetingTransport: local.meetingTransport };
}
export function controlBinding(local) {
  return { ...local.binding, tenant_id: local.domainBinding.tenant_id };
}
export const contactLinks = Object.freeze([
  Object.freeze({ contactId: 'seed-ul-alice-a', emailIndex: 1,
    address: 'alice.selected@example.invalid', memberId: 'attendee-a' }),
  Object.freeze({ contactId: 'seed-ul-alice-b', emailIndex: 0,
    address: 'alice.alternate@example.invalid', memberId: 'attendee-b' }),
]);

