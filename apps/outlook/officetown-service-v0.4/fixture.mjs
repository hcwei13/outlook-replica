import { createHash } from 'node:crypto';
import { createSyntheticSettingsSeed } from '../settings-v0.1/seed.mjs';
import { VERSION } from './protocol.mjs';

// Test/deployment example only. Production Host must explicitly choose its own
// registry, seeds and grants; createService never supplies default identities.
export function createLabConfiguration({ world = 'scaling-lab-outlook',
  tenant = 'scaling-lab-outlook-tenant', npcs = ['npc-a', 'npc-b'] } = {}) {
  const mailboxes = npcs.map(npc => {
    const mailbox_id = npc + '-mailbox';
    const binding = { principal_id: npc, task_id: 'host-bootstrap', attempt_id: 'owner-init' };
    const domain = { principal_id: npc, tenant_id: tenant, mailbox_id };
    const address = npc + '@lab.invalid';
    const folders = [
      ['root', 'Mailbox', null, false], ['inbox', 'Inbox', 'root', false],
      ['drafts', 'Drafts', 'root', false], ['sent', 'Sent', 'root', false],
      ['deleted', 'Deleted', 'root', false], ['recoverable', 'Recoverable', 'root', true],
      ['archive', 'Archive', 'root', false],
    ].map(([suffix, displayName, parent, isHidden]) => ({ id: npc + '-' + suffix,
      displayName, parentFolderId: parent === null ? null : npc + '-' + parent, isHidden }));
    const settings = createSyntheticSettingsSeed();
    settings.binding = domain;
    settings.mailboxSettings.archiveFolder = npc + '-archive';
    const configuration = {
      world_id: world, binding,
      mail: { scopes: ['Mail.ReadWrite', 'Mail.Send'], upload_now: 1893456000000,
        seed_json: JSON.stringify({ schema_version: 'MA-C1.2', clock: '2030-01-01T00:00:00.000Z',
          mail_root_folder_id: npc + '-root', inbox_folder_id: npc + '-inbox',
          drafts_folder_id: npc + '-drafts', sent_items_folder_id: npc + '-sent',
          deleted_items_folder_id: npc + '-deleted', recoverable_items_deletions_folder_id: npc + '-recoverable',
          mailbox_from: { emailAddress: { address } }, folders, messages: [], attachments: [], submissions: [],
          mime_identity_namespace: createHash('sha256').update(world + ':' + npc).digest('hex').slice(0, 32),
          mime_metadata: [] }) },
      contacts: { seed: { binding: domain, default_contacts_folder_id: npc + '-contacts', contacts: [] },
        grants: ['Contacts.ReadWrite'] },
      settings: { seed: settings, grants: ['MailboxSettings.ReadWrite'] },
      calendar: { seed: { binding: { ...domain, calendar_id: npc + '-calendar' }, events: [] },
        grants: ['Calendars.ReadWrite'] },
      meetings: { binding: { ...binding, tenant_id: tenant }, roster: [
        { memberId: npc, role: 'organizer', label: npc,
          binding: { ...domain, calendar_id: npc + '-calendar' }, grants: ['Calendars.ReadWrite'] },
      ] },
    };
    return { mailbox_id, npc_id: npc, address, configuration };
  });
  return { version: VERSION, world_id: world, mailboxes };
}
