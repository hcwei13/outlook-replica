import { ADAPTER as PREDECESSOR, OPERATIONS as PREDECESSOR_OPERATIONS, PATTERNS } from '../adapter-v0.3/contract.mjs';

export { PATTERNS, SETTINGS_OPERATIONS } from '../adapter-v0.3/contract.mjs';
export const ADAPTER = Object.freeze({ ...PREDECESSOR, version: '0.4.0' });

function freezeTree(value) {
  if (value && typeof value === 'object' && !Object.isFrozen(value)) {
    for (const child of Object.values(value)) freezeTree(child);
    Object.freeze(value);
  }
  return value;
}

const idSchema = { type: 'string', minLength: 1, maxLength: 1024,
  pattern: PATTERNS.id, not: { enum: ['.', '..'] },
  description: 'Case-sensitive opaque ID, percent-encoded once as one path segment.',
};
const bodySchema = {
  type: 'object', properties: {
    content_type: { type: 'string', enum: ['application/json'] },
    text: { type: 'string', minLength: 1, maxLength: 131072,
      description: 'Raw JSON text, UTF-8 encoded once without parsing or rewriting.',
    },
  }, required: ['content_type', 'text'], additionalProperties: false,
};

// Project-owned bounded wrapper definitions, not a Microsoft MCP catalog.
export const ATTACHMENT_OPERATIONS = freezeTree([
  ['add', 'POST', '', 'Add a file attachment to a message; the backend applies draft and permission rules.'],
  ['list', 'GET', '', 'List attachments owned by one current message.'],
  ['get', 'GET', '/{attachment_id}', 'Read one attachment owned by the specified message.'],
  ['delete', 'DELETE', '/{attachment_id}', 'Delete one attachment; 204 has a zero-byte body.'],
  ['raw', 'GET', '/{attachment_id}/$value', 'Read raw attachment bytes without MIME parsing or JSON rewriting.'],
].map(([action, method, suffix, description]) => {
  const properties = { message_id: idSchema };
  if (suffix) properties.attachment_id = idSchema;
  if (action === 'add') properties.body = bodySchema;
  return {
    id: `mail.attachment_${action}`, method, path: `/me/messages/{message_id}/attachments${suffix}`,
    bodyTypes: action === 'add' ? ['application/json'] : [], collection: action === 'list',
    leastDelegatedPermission: method === 'GET' ? 'Mail.Read' : 'Mail.ReadWrite',
    tool: {
      name: `outlook_mail_attachment_${action}`, description,
      inputSchema: { type: 'object', properties, required: Object.keys(properties), additionalProperties: false },
      outputSchema: PREDECESSOR_OPERATIONS[0].tool.outputSchema,
      annotations: { readOnlyHint: method === 'GET', destructiveHint: method !== 'GET', openWorldHint: true },
    },
  };
}));

// All twelve predecessor objects (including their tool objects) retain identity.
export const OPERATIONS = Object.freeze([...PREDECESSOR_OPERATIONS, ...ATTACHMENT_OPERATIONS]);
export function listTools() {
  return structuredClone({ tools: OPERATIONS.map(({ tool }) => tool) });
}
