import { ADAPTER as PREDECESSOR, OPERATIONS as MAIL_OPERATIONS } from '../adapter/contract.mjs';

export { PATTERNS } from '../adapter/contract.mjs';
export const ADAPTER = Object.freeze({ ...PREDECESSOR, version: '0.2.0' });

function freezeTree(value) {
  if (value && typeof value === 'object' && !Object.isFrozen(value)) {
    for (const child of Object.values(value)) freezeTree(child);
    Object.freeze(value);
  }
  return value;
}

// Exact input schemas from settings-contract-v0.1. The raw body is not a parsed
// settings object; this wrapper remains independent of the synthetic backend.
const getInput = { type: 'object', properties: {}, required: [], additionalProperties: false };
const updateInput = {
  type: 'object',
  properties: { body: {
    type: 'object',
    properties: {
      content_type: { type: 'string', enum: ['application/json'] },
      text: { type: 'string', minLength: 1, maxLength: 65536 },
    },
    required: ['content_type', 'text'], additionalProperties: false,
  } },
  required: ['body'], additionalProperties: false,
};

export const SETTINGS_OPERATIONS = freezeTree([
  ['get', 'GET', getInput, 'Read the bound mailbox settings.', 'MailboxSettings.Read'],
  ['update', 'PATCH', updateInput, 'Update supplied mailbox settings; backend applies settings and permission rules.', 'MailboxSettings.ReadWrite'],
].map(([action, method, inputSchema, description, permission]) => ({
  id: `mailbox_settings.${action}`, method, path: '/me/mailboxSettings',
  bodyTypes: action === 'get' ? [] : ['application/json'], collection: false,
  leastDelegatedPermission: permission,
  tool: {
    name: `outlook_mailbox_settings_${action}`, description, inputSchema,
    outputSchema: MAIL_OPERATIONS[0].tool.outputSchema,
    annotations: { readOnlyHint: method === 'GET', destructiveHint: method !== 'GET', openWorldHint: true },
  },
})));

// Reuse the original definitions by identity; no copied/edited mail schema.
export const OPERATIONS = Object.freeze([...MAIL_OPERATIONS, ...SETTINGS_OPERATIONS]);

export function listTools() {
  return structuredClone({ tools: OPERATIONS.map(({ tool }) => tool) });
}
