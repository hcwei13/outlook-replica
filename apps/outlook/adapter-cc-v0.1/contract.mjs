import { PATTERNS as HTTP_PATTERNS } from '../adapter/contract.mjs';

export const ADAPTER = Object.freeze({
  id: 'app-replica.outlook-cc-adapter', version: '0.1.0', graphVersion: '/v1.0',
  qualification: 'synthetic_local_unqualified',
});
export const PATTERNS = Object.freeze({
  contactId: '^[A-Za-z0-9._~-]{1,128}$', eventId: '^[A-Za-z0-9_-]{1,128}$',
  headerName: HTTP_PATTERNS.headerName, headerValue: HTTP_PATTERNS.headerValue,
});

function freezeTree(value) {
  if (value && typeof value === 'object' && !Object.isFrozen(value)) {
    for (const child of Object.values(value)) freezeTree(child);
    Object.freeze(value);
  }
  return value;
}

const bodySchema = {
  type: 'object', properties: {
    content_type: { type: 'string', const: 'application/json' },
    text: { type: 'string', minLength: 1, maxLength: 65536,
      description: 'Raw JSON text, at most 65536 UTF-8 bytes; encoded once without parsing or rewriting.' },
  }, required: ['content_type', 'text'], additionalProperties: false,
};
const actions = [
  ['list', 'GET', false, false], ['get', 'GET', true, false],
  ['create', 'POST', false, true], ['update', 'PATCH', true, true],
  ['delete', 'DELETE', true, false],
];

// A new local catalog; no mail/settings or Host control tools are inherited.
export const OPERATIONS = freezeTree([
  ['contact', '/me/contacts', PATTERNS.contactId],
  ['event', '/me/calendar/events', PATTERNS.eventId],
].flatMap(([domain, collection, pattern]) => actions.map(([action, method, hasId, hasBody]) => {
  const idKey = `${domain}_id`;
  const properties = {};
  if (hasId) properties[idKey] = { type: 'string', minLength: 1, maxLength: 128, pattern };
  if (hasBody) properties.body = bodySchema;
  return {
    id: `${domain}.${action}`, method, idKey, hasId, hasBody, pattern,
    path: collection,
    tool: {
      name: `outlook_${domain}_${action}`,
      description: `${action} ${domain} data under the bounded local CC-${domain === 'contact' ? 'C1' : 'E1'} contract.`,
      inputSchema: { type: 'object', properties, required: Object.keys(properties), additionalProperties: false },
      annotations: { readOnlyHint: method === 'GET', destructiveHint: method !== 'GET', openWorldHint: true },
    },
  };
})));

export function listTools() {
  return structuredClone({ tools: OPERATIONS.map(({ tool }) => tool) });
}
