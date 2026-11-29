import { OPERATIONS as MAIL_OPERATIONS, PATTERNS } from '../adapter-v0.4/contract.mjs';
import { OPERATIONS as CC_OPERATIONS } from '../adapter-cc-v0.1/contract.mjs';

export { PATTERNS };
export const ADAPTER = Object.freeze({
  id: 'app-replica.outlook-unified-adapter', version: '0.1.0', graphVersion: '/v1.0',
  qualification: 'synthetic_local_unqualified',
});

function freezeTree(value) {
  if (value && typeof value === 'object' && !Object.isFrozen(value)) {
    for (const child of Object.values(value)) freezeTree(child);
    Object.freeze(value);
  }
  return value;
}

const idSchema = { type: 'string', minLength: 1, maxLength: 1024,
  pattern: PATTERNS.id, not: { enum: ['.', '..'] },
  description: 'Case-sensitive folder ID, at most 1024 UTF-8 bytes, encoded once as one segment.',
};
const bodySchema = {
  type: 'object', properties: {
    content_type: { type: 'string', const: 'application/json' },
    text: { type: 'string', minLength: 1, maxLength: 65536,
      description: 'Raw JSON text, at most 65536 UTF-8 bytes; encoded once without rewriting.' },
  }, required: ['content_type', 'text'], additionalProperties: false,
};

export const FOLDER_OPERATIONS = freezeTree([
  ['list_root', 'GET', '', false, true],
  ['get', 'GET', '/{folder_id}', false, false],
  ['create_root', 'POST', '', true, false],
  ['list_children', 'GET', '/{folder_id}/childFolders', false, true],
  ['create_child', 'POST', '/{folder_id}/childFolders', true, false],
  ['rename', 'PATCH', '/{folder_id}', true, false],
  ['move', 'POST', '/{folder_id}/move', true, false],
  ['delete', 'DELETE', '/{folder_id}', false, false],
].map(([action, method, suffix, hasBody, collection]) => {
  const properties = {};
  if (suffix) properties.folder_id = idSchema;
  if (hasBody) properties.body = bodySchema;
  return {
    id: `folders.${action}`, method, path: `/me/mailFolders${suffix}`,
    bodyTypes: hasBody ? ['application/json'] : [], collection,
    leastDelegatedPermission: method === 'GET' ? 'Mail.Read' : 'Mail.ReadWrite',
    tool: {
      name: `outlook_folders_${action}`,
      description: `${action} under the bounded local F-C1 folder contract.`,
      inputSchema: { type: 'object', properties, required: Object.keys(properties), additionalProperties: false },
      outputSchema: MAIL_OPERATIONS[0].tool.outputSchema,
      annotations: { readOnlyHint: method === 'GET', destructiveHint: method !== 'GET', openWorldHint: true },
    },
  };
}));

// Reuse definitions, tools and nested schemas by identity; only outward lists clone.
export const OPERATIONS = Object.freeze([...MAIL_OPERATIONS, ...CC_OPERATIONS, ...FOLDER_OPERATIONS]);
export function listTools() {
  return structuredClone({ tools: OPERATIONS.map(({ tool }) => tool) });
}
