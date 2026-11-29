import { OPERATIONS as ORDINARY_OPERATIONS } from '../unified-v0.4/contract.mjs';
import { OPERATIONS as MAIL_OPERATIONS } from '../adapter/contract.mjs';
import { NEW3 } from '../adapter-upload-v0.1/contract.mjs';

export const ADAPTER = Object.freeze({ id: 'app-replica.outlook-unified-mail-actions-adapter',
  version: '0.1.0', qualification: 'synthetic_protocol_unqualified' });
// Original47 retain exact schemas. Three JSON-only actions share the native owner.
const actionDefinitions = [
  ['reply_all', 'replyAll', 'Mail.Send', 'Reply to all captured recipients; acceptance is not delivery.'],
  ['forward', 'forward', 'Mail.Send', 'Forward to explicit recipients; acceptance is not delivery.'],
  ['copy', 'copy', 'Mail.ReadWrite', 'Copy to an existing supported folder; returns201.'],
];
const template = MAIL_OPERATIONS.find(operation => operation.id === 'mail.move');
function freezeTree(value) {
  if (value && typeof value === 'object') { for (const child of Object.values(value)) freezeTree(child); Object.freeze(value); }
  return value;
}
export const MAIL_ACTIONS = freezeTree(actionDefinitions.map(([name, path, permission, description]) => ({
  ...structuredClone(template), id: 'mail.' + name, path: '/me/messages/{message_id}/' + path,
  leastDelegatedPermission: permission,
  tool: { ...structuredClone(template.tool), name: 'outlook_mail_' + name, description },
})));
export const OPERATIONS = Object.freeze([...ORDINARY_OPERATIONS, ...NEW3, ...MAIL_ACTIONS]);
export const UPLOAD_TOOL_NAMES = Object.freeze(NEW3.map(operation => operation.tool.name));
export function listTools() {
  return structuredClone({ tools: OPERATIONS.map(({ tool }) => tool) });
}

