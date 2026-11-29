import { OPERATIONS as MAIL_OPERATIONS } from '../adapter-v0.4/contract.mjs';
import { OPERATIONS as CC_OPERATIONS } from '../adapter-cc-query-v0.2/contract.mjs';

export const ADAPTER = Object.freeze({
  id: 'app-replica.outlook-unified-adapter', version: '0.1.0',
  qualification: 'synthetic_local_unqualified',
});

export const MAIL_TOOL_NAMES = Object.freeze([
  'outlook_mail_list',
  'outlook_mail_folder_list',
  'outlook_mail_get',
  'outlook_mail_create_draft',
  'outlook_mail_update',
  'outlook_mail_send_draft',
  'outlook_mail_send',
  'outlook_mail_delete',
  'outlook_mail_reply',
  'outlook_mail_move',
  'outlook_mailbox_settings_get',
  'outlook_mailbox_settings_update',
  'outlook_mail_attachment_add',
  'outlook_mail_attachment_list',
  'outlook_mail_attachment_get',
  'outlook_mail_attachment_delete',
  'outlook_mail_attachment_raw',
]);

export const CONTACT_TOOL_NAMES = Object.freeze([
  'outlook_contact_list',
  'outlook_contact_get',
  'outlook_contact_create',
  'outlook_contact_update',
  'outlook_contact_delete',
]);

function selectOperations(source, names) {
  const byName = new Map(source.map(operation => [operation.tool.name, operation]));
  if (byName.size !== source.length) throw new TypeError('Duplicate source tool definition.');
  return names.map(name => {
    const operation = byName.get(name);
    if (!operation) throw new TypeError('Missing selected tool definition.');
    return operation;
  });
}

// Select by exact name, retaining definition identity without inheriting events
// or any tools a future predecessor might add.
export const OPERATIONS = Object.freeze([
  ...selectOperations(MAIL_OPERATIONS, MAIL_TOOL_NAMES),
  ...selectOperations(CC_OPERATIONS, CONTACT_TOOL_NAMES),
]);

export function listTools() {
  return structuredClone({ tools: OPERATIONS.map(({ tool }) => tool) });
}
