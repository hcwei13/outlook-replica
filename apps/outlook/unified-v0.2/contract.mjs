import { OPERATIONS as PREDECESSOR_OPERATIONS } from '../unified-v0.1/contract.mjs';
import { OPERATIONS as HISTORICAL_OPERATIONS } from '../adapter-unified-v0.1/contract.mjs';

export const ADAPTER = Object.freeze({
  id: 'app-replica.outlook-unified-local-adapter', version: '0.2.0',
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

export const FOLDER_TOOL_NAMES = Object.freeze([
  'outlook_folders_list_root',
  'outlook_folders_get',
  'outlook_folders_create_root',
  'outlook_folders_list_children',
  'outlook_folders_create_child',
  'outlook_folders_rename',
  'outlook_folders_move',
  'outlook_folders_delete',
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

// Exact selected names retain definition identity without inheriting historical
// events, old CC routes or any tools a future predecessor might add.
export const OPERATIONS = Object.freeze([
  ...selectOperations(PREDECESSOR_OPERATIONS, [...MAIL_TOOL_NAMES, ...CONTACT_TOOL_NAMES]),
  ...selectOperations(HISTORICAL_OPERATIONS, FOLDER_TOOL_NAMES),
]);

export function listTools() {
  return structuredClone({ tools: OPERATIONS.map(({ tool }) => tool) });
}
